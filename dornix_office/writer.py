"""Text: ded itself, with all its functions, as one of the programs of the office.

What is added: documents of Word and LibreOffice are edited as Markdown, letters are filled in
from the address book or a table, and other programs of the office are one key away.
"""

import argparse
import datetime
import os
import re

from ded import books, crypt, syntax
from ded.app import MENU_ALT, App as Ded
from ded.buffer import Buffer
from ded.document import Document
from ded.i18n import N_, _, get_language
from ded.reader import Reader
from ded.ui import hot_match, parse_hot

from . import formats, markup, merge, rtf
from .base import FormatError, OfficeApp, ext_of, office_menu, readable
from .dates import fmt_date
from .widgets import OfficeUI

DOCUMENTS = {".docx": markup.to_docx, ".odt": markup.to_odt, ".rtf": rtf.write}
SAVE = ((".docx", "Word"), (".odt", "LibreOffice"), (".rtf", "RTF"), (".md", "Markdown"), (".txt", N_("Text")))


class DocBuffer(Buffer):
    """A document of Word, LibreOffice and the like that is shown and edited as Markdown."""

    kind = ".docx"
    title = ""
    lost = ()               # what the file has and we cannot keep
    agreed = False          # the person knows about that
    unlocker = None

    def load(self, path, codec=None, unlock=None):
        self.unlocker = unlock
        super().load(path, codec, unlock)

    def set_data(self, data, codec=None):
        protected = self.unlocker is not None and formats.is_locked(data)
        if protected:
            data = self.unlocker(data)[0]
        try:
            blocks, self.title, self.lost = formats.read_document(data, self.kind) if data else ([], "", ())
        except (FormatError, OSError, MemoryError):
            raise
        except Exception as e:      # a damaged file can break any reader in any way
            raise FormatError(str(e) or type(e).__name__)
        if protected:
            self.lost = list(self.lost) + [_("the password of the file")]
        self.set_text(markup.show(blocks))
        self.encoding = self.disk_encoding = "utf-8"
        self.lossy = False
        self.eol = "\n"

    def encode(self, codec=None):
        return DOCUMENTS[self.kind](markup.parse(self.text()), self.title)

    @staticmethod
    def adopt(buf, ext):
        """Turn an ordinary text into a document of this kind, or back."""
        if ext in DOCUMENTS:
            if not isinstance(buf, DocBuffer):
                buf.__class__ = DocBuffer
                buf.encoding, buf.eol, buf.lossy = "utf-8", "\n", False
            buf.kind = ext
        elif isinstance(buf, DocBuffer):
            buf.__class__ = Buffer


class Writer(Ded):
    NAME = "writer"
    TITLE = "Dornix Editor (DED)"
    SHORT_TITLE = "DED"
    OPEN = ()
    closed = False

    # the parts that do not know about texts are the same in all programs
    for _n in ("cmd_home", "leave", "cmd_next_app", "cmd_exit_office", "export", "cmd_about", "_unlock", "draw_menubar"):
        locals()[_n] = OfficeApp.__dict__[_n]
    del _n

    def __init__(self, office):
        self.office = office
        super().__init__(argparse.Namespace(files=[], encoding=None, read=False, diff=False))
        self.ui = OfficeUI(self)
        self.cfg, self.state, self.pal = office.cfg, office.state, office.pal
        self.scr, self.keys = office.scr, office.keys
        for k, cmd in (("M-q", "home"), ("F11", "home"), ("C-F6", "next_app"), ("S-F4", "markup")):
            self.bind.setdefault(k, cmd)
        self.records = None         # what the letters are filled in from: (name, [{field: text}])
        if self.cfg["spell_check"]:
            self._start_speller()

    # ================================================================ life in the office
    def begin(self):
        if not self.docs:
            self._open_initial()

    def loop(self):
        text = self.office.clip[0]
        if text and text != self.clip[0]:       # copied in another program
            self.clip = (text, False)
        super().loop()

    def on_idle(self):
        super().on_idle()
        self.office.tick(self)

    def cmd_quit(self):
        if self.may_quit():
            self.shut()
            self.leave(None)

    def may_quit(self):
        """ded asks its questions, remembers the session and says if it may end."""
        super().cmd_quit()
        done = not self.running
        self.running = True
        return done

    def shut(self):
        for d in self.docs:
            self._drop_autosave(d)
        self.closed = True
        self.copies.close()

    def language_changed(self):
        self.autocorrect.ui_lang = get_language()

    def _set_clip(self, text, col):
        super()._set_clip(text, col)
        self.office.clip = (text, None)

    def cmd_language(self):
        super().cmd_language()
        self.office.new_language()

    # ================================================================ menus
    def _all_menus(self):
        menus = [("≡", office_menu())]
        for i, (title, items) in enumerate(super()._all_menus()):
            items = list(items)
            if i == 0:
                at = next(k for k, it in enumerate(items) if it and it[2] == "export")
                items[at + 1:at + 1] = [(_("Export with headin&gs and tables..."), "", "export_document")]
            elif i == 4:
                items += [None, (_("&Headings, lists, tables..."), "S-F4", "markup")]
            elif i == 7:
                items += [None, (_("Mail mer&ge: letters from a list..."), "", "merge"), (_("Fiel&d of a letter..."), "", "field")]
            menus.append((title, items))
        return menus

    def _menu_for_alt(self, ch):
        for i, (title, _items) in enumerate(self.menus):
            t, hi = parse_hot(title)
            if hi >= 0 and hot_match(ch, t[hi]):
                return i
        return MENU_ALT.index(ch) + 1 if ch in MENU_ALT else None

    def cmd_menu(self):
        self.run_menu(1)

    cmd_help = OfficeApp.cmd_help

    # ================================================================ files
    def open_path(self, path, codec=None, quiet=False, log=True, locks=(), restore=False):
        path = os.path.abspath(os.path.expanduser(path))
        ext = ext_of(path)
        program, document = formats.about(path)
        if program not in (None, "writer") and log and codec is None:
            self.office.open(path, self)
            return None
        if not document or codec is not None or os.path.isdir(path):
            return super().open_path(path, codec, quiet, log, locks, restore)
        for d in self.docs:
            if d.buf.path and os.path.abspath(d.buf.path) == path:
                self.show_doc(d)
                return d
        buf = DocBuffer(path)
        buf.kind = ext
        if os.path.exists(path):
            try:
                if not self._load(buf, path, None, locks):
                    return None
            except (OSError, FormatError, ValueError, KeyError) as e:
                if not self.docs:
                    self.new_doc()
                self.ui.message(_("Error"), _("Cannot open file:\n%s\n%s") % (path, readable(e)), error=True)
                return None
        d = Document(buf, self.settings)
        d.lang = "markdown"
        self._add_doc(d)
        pos = self.state.position(path)
        if pos:
            d.set_cursor(max(0, min(pos[0], len(d.lines) - 1)), pos[1])
        self.state.touch(path)
        if buf.stamp is not None:
            self.message(_("Opened: %s. S-F4 - headings, lists, tables") % buf.name)
        else:
            self.message(_("New file: %s") % buf.name)
        self._offer_autosave(d, restore)
        return d

    def save_doc(self, doc=None, path=None, unprotect=False):
        doc = doc or self.doc
        buf = doc.buf
        target = path or buf.path
        if target is None:
            return super().save_doc(doc, path, unprotect)
        old = buf.__class__, getattr(buf, "kind", None)
        ext = ext_of(target)
        if ext not in DOCUMENTS and (ext in formats.DOCUMENTS + formats.OFFICE_DOCUMENTS or isinstance(buf, DocBuffer) and target == buf.path):
            self.ui.message(_("Save"), _("Files of this type can only be opened, not saved.\nChoose another name."))
            return self.save_as(doc)
        if isinstance(buf, DocBuffer) and buf.lost and not buf.agreed and ext in DOCUMENTS and target == buf.path:
            if not self.ui.confirm(_("Save"), _("\"%s\" has parts that Dornix Office does not know:\n%s\n"
                                                "They will be lost. Save anyway?") % (buf.name, ", ".join(buf.lost)),
                                   default=1, cancel=False):
                return self._not_saved(buf)
            buf.agreed = True
        DocBuffer.adopt(buf, ext)
        lang = doc.lang
        ok = super().save_doc(doc, path, unprotect)
        if not ok and buf.path != target and buf.__class__ is not old[0]:
            buf.__class__ = old[0]
        if ok and isinstance(buf, DocBuffer):
            doc.lang = "markdown"
            self.message(_("Saved: %s") % buf.name)
        elif ok and path is None:
            doc.lang = lang
        return ok

    def save_as(self, doc=None):
        doc = doc or self.doc
        buf = doc.buf
        if not isinstance(buf, DocBuffer) or buf.kind in DOCUMENTS:
            return super().save_as(doc)
        name = os.path.splitext(buf.name)[0] + ".docx"
        path = self.ask_path(_("Save as") + " (%s)" % ", ".join(e for e, _n in SAVE), name, SAVE, buf.path)
        return self.save_doc(doc, path) if path else self._not_saved(buf)

    def reload_doc(self, d):
        b = d.buf
        if not isinstance(b, DocBuffer):
            return super().reload_doc(d)
        tmp = DocBuffer()
        tmp.kind = b.kind
        try:
            tmp.load(b.path, None, lambda data: self._unlock(data, b.name, [b.lock]))
        except crypt.CryptError as e:
            self._tell(b.path, e)
            return False
        except (OSError, ValueError, KeyError):
            return False
        b.disk_lock, b.lock = tmp.lock, tmp.lock or b.lock
        d.clear_sel()
        d.set_text(tmp.text())
        b.title, b.lost, b.agreed = tmp.title, tmp.lost, False
        b.close_group()
        b.saved_id, b.stamp, b.readonly = b.state_id, tmp.stamp, tmp.readonly
        return True

    def cmd_read_book(self):
        b = self.doc.buf
        if not isinstance(b, DocBuffer):
            return super().cmd_read_book()
        self.read_book_file(b.path, "utf-8", data=b.text().encode("utf-8", "replace"), name=b.name + ".md")

    def new_text(self, text, lang=None):
        """A new window with a text made by another program."""
        d = Document(Buffer(), self.settings)
        self._add_doc(d)
        d.lang = lang
        d.insert_text(text, "paste")
        d.buf.close_group()
        d.set_cursor(0, 0)
        return d

    # ================================================================ formatted documents
    def cmd_export_document(self):
        d = self.doc
        text = d.sel_text()[0] if d.has_sel() else d.buf.text()
        title = next((markup.plain(b[2]) for b in markup.parse(text) if b[0] == "h"), "")

        def make(ext):
            blocks = markup.parse(text)
            if ext == ".html":
                return markup.to_html(blocks, title or d.buf.name).encode("utf-8")
            if ext == ".pdf":
                return self.office.to_pdf(markup.to_docx(blocks, title), ".docx")
            return DOCUMENTS[ext](blocks, title)
        self.export(_("Export with headings and tables"),
                    ((".docx", "Word"), (".odt", "LibreOffice"), (".rtf", "RTF"), (".html", "HTML"), (".pdf", "PDF")), make)

    ask_path = OfficeApp.ask_path

    def _called(self):
        return self.doc.buf.path, ""

    def _folder(self):
        p = self.doc.buf.path
        return os.path.dirname(os.path.abspath(p)) if p else os.getcwd()

    def cmd_markup(self):
        """Headings and the like, written the way DOCX, ODT and PDF understand."""
        items = [(_("Bold"), "**", "**"), (_("Italic"), "*", "*"), (_("Underlined"), "<u>", "</u>"),
                 (_("Struck out"), "~~", "~~"), (_("Heading 1"), "# ", None), (_("Heading 2"), "## ", None),
                 (_("Heading 3"), "### ", None), (_("List"), "- ", None), (_("Numbered list"), "1. ", None),
                 (_("Quotation"), "> ", None), (_("In the center"), "-> ", " <-"), (_("To the right"), "-> ", None),
                 (_("Link..."), "link", None), (_("Table..."), "table", None), (_("Line across the page"), "\n---\n", ""),
                 (_("New page"), "\n" + markup.PAGE + "\n", ""), (_("Table of contents"), "contents", None),
                 (_("See how it will look (as a book)"), "look", None)]
        w = max(len(t) for t, _a, _b in items)
        i = self.ui.choose(_("Headings, lists, tables"),
                           ["%s   %s" % (t.ljust(w), "" if a in ("link", "table", "contents", "look") else
                                         (a + "..." + (b or "")).replace("\n", "")) for t, a, b in items], filterable=True)
        if i is None:
            return
        _t, a, b = items[i]
        d = self.doc
        if a == "look":
            b = d.buf
            return self.read_book_file(None, "utf-8", data=b.text().encode("utf-8", "replace"), name="text.md")
        if a == "link":
            text = d.sel_text()[0] if d.has_sel() else ""
            v = self.ui.form(_("Link"), [{"type": "edit", "name": "text", "label": _("&Text:"), "value": text},
                                         {"type": "edit", "name": "url", "label": _("&Address:"), "value": "https://", "fresh": False}],
                             check=lambda v: None)
            if v and v["url"].strip():
                d.insert_text("[%s](%s)" % (v["text"] or v["url"], v["url"].strip()), "paste")
        elif a == "table":
            self._insert_table()
        elif a == "contents":
            heads = [b for b in markup.parse(d.buf.text()) if b[0] == "h"]
            if not heads:
                return self.message(_("There are no headings yet"))
            top = min(b[1] for b in heads)
            d.insert_text("\n".join("   " * (b[1] - top) + "- " + markup.plain(b[2]) for b in heads) + "\n", "paste")
        elif b is None or a == "-> ":
            self._mark_lines(a, b or "")
        elif b == "":
            d.clear_sel()
            d.set_cursor(d.r, len(d.line()))
            d.insert_text("\n" + a, "paste")
        else:
            text = d.sel_text()[0] if d.has_sel() else ""
            d.insert_text(a + text + b, "paste")
            if not text:
                d.set_cursor(d.r, d.c - len(b))
        d.buf.close_group()

    def _mark_lines(self, a, b):
        """Put a mark before the chosen lines; the old mark of the line goes away."""
        d = self.doc
        lo = hi = d.r
        if d.has_sel():
            (r1, _c1), (r2, c2) = d.sel_range()
            lo, hi = r1, r2 - (1 if c2 == 0 and r2 > r1 else 0)
        n = 1
        d._begin("edit")
        for r in range(lo, hi + 1):
            line = d.lines[r]
            if not line.strip() and hi > lo:
                continue
            m = re.match(r"(\s*)(#{1,6}\s+|[-*+]\s+|\d+[.)]\s+|>\s?|->\s*)?(.*?)(\s*<-)?$", line)
            space, old, text = m.group(1), (m.group(2) or "").strip(), m.group(3)
            mark = "%d. " % n if a == "1. " else a
            same = old == a.strip() and not b or a == "1. " and old[:1].isdigit()
            new = space + ("" if same else mark) + text + ("" if same else b)
            n += 1
            d.buf.replace(r, 0, r, len(line), new)
        d.clear_sel()
        d.set_cursor(hi, len(d.lines[hi]) - (len(b) if d.lines[hi].endswith(b) and b else 0))
        d._end()

    def _insert_table(self):
        v = self.ui.form(_("Table"), [{"type": "edit", "name": "cols", "label": _("&Columns:"), "value": "3"},
                                      {"type": "edit", "name": "rows", "label": _("&Rows:"), "value": "3"}],
                         check=lambda v: None if all(x.strip().isdigit() and 0 < int(x) <= 50 for x in v.values())
                         else _("Not a suitable number"))
        if v is None:
            return
        n, rows = int(v["cols"]), int(v["rows"])
        d = self.doc
        d.clear_sel()
        d.set_cursor(d.r, len(d.line()))
        line = "|" + "            |" * n
        start = d.r + (2 if d.line().strip() else 0)
        d.insert_text(("\n\n" if d.line().strip() else "") + "\n".join([line, "|" + "------------|" * n] + [line] * rows) + "\n", "paste")
        d.set_cursor(start, 2)

    # ================================================================ letters
    def _source(self, again=False):
        """[{field: text}] to fill in letters from."""
        if self.records and not again:
            return self.records
        i = self.ui.choose(_("Where are the names and addresses?"),
                           [_("My contacts"), _("A group of my contacts..."), _("A table or a database: XLSX, ODS, CSV, DXDB, VCF...")])
        if i is None:
            return None
        try:
            if i < 2:
                name, rows = merge.contacts(self, i == 1)
            else:
                path = self.ui.file_dialog(_("Open file"), self._folder())
                if not path:
                    return None
                name, rows = merge.table(self, path)
        except (OSError, FormatError, crypt.CryptError) as e:
            self.ui.message(_("Letters"), readable(e), error=True)
            return None
        if not rows:
            self.ui.message(_("Letters"), _("There are no records there."), error=True)
            return None
        self.records = name, rows
        return self.records

    def cmd_field(self):
        source = self._source()
        if not source:
            return
        name, rows = source
        fields = list(rows[0]) + [_("Today")]
        items = ["%s   %s" % (f, next((str(r[f]) for r in rows if r.get(f)), "") if f != _("Today") else fmt_date(datetime.date.today()))
                 for f in fields] + [_("Another list...")]
        i = self.ui.choose(_("Field: %s") % name, items, filterable=True)
        if i is None:
            return
        if i == len(items) - 1:
            if self._source(again=True):
                self.cmd_field()
            return
        self.doc.insert_text("{{%s}}" % fields[i], "paste")

    def cmd_merge(self):
        text = self.doc.buf.text()
        used = merge.fields(text)
        if not used:
            return self.ui.message(_("Letters"), _("There are no fields in the text yet. Choose Tools - Field of a letter: "
                                                   "it puts {{Name}} where the name should be."))
        source = self._source(again=True)
        if not source:
            return
        name, rows = source
        known = {f.lower() for f in rows[0]} | {_("Today").lower()}
        wrong = [f for f in used if f.lower() not in known]
        if wrong and not self.ui.confirm(_("Letters"), _("The list \"%s\" has no such fields:\n%s\nLeave them empty?") % (
                name, ", ".join(wrong)), default=1, cancel=False):
            return
        i = self.ui.choose(_("Letters: %d") % len(rows), [_("All in one new text, each from a new page"),
                                                         _("Every letter in a file of its own...")])
        if i is None:
            return
        letters = [merge.fill(text, r) for r in rows]
        if i == 0:
            self.new_text(("\n\n" + markup.PAGE + "\n\n").join(letters), "markdown")
            return self.message(_("Letters: %d") % len(letters))
        folder = self.ui.prompt(_("Letters"), _("&Folder for the files:"), os.path.join(self._folder(), _("letters")))
        if not folder:
            return
        ext = self.ui.choose(_("Format"), ["DOCX", "ODT", "TXT"])
        if ext is None:
            return
        ext = (".docx", ".odt", ".txt")[ext]
        folder = os.path.abspath(os.path.expanduser(folder))
        try:
            os.makedirs(folder, exist_ok=True)
            for k, (letter, row) in enumerate(zip(letters, rows), 1):
                who = re.sub(r'[\\/:*?"<>|\x00-\x1f]', " ", str(next((v for v in row.values() if v), ""))).strip()[:60]
                data = letter.encode("utf-8", "replace") if ext == ".txt" else DOCUMENTS[ext](markup.parse(letter))
                path = os.path.join(folder, "%03d %s%s" % (k, who, ext))
                if os.path.exists(path):
                    raise FormatError(_("There is a file with this name already: %s") % path)
                self._write_over(path, data)
        except (OSError, FormatError) as e:
            return self.ui.message(_("Error"), readable(e), error=True)
        self.message(_("Written: %d, folder %s") % (len(letters), folder))


def read_book(app, path):
    """ded's reading mode over the window of any program."""
    data = None
    name = path
    try:
        if crypt.is_encrypted_file(path):
            with open(path, "rb") as f:
                data = app._unlock(f.read(), os.path.basename(path))[0]
            name = syntax.without_age(path)
        app._busy(_("Opening the book..."))
        book = books.load(name, data=data)
    except crypt.CryptError as e:
        return app._tell(path, e)
    except (books.BookError, OSError) as e:
        app.msg = None
        return app.ui.message(_("Reading mode"), _("Cannot open the book:\n%s\n%s") % (os.path.basename(path), e), error=True)
    app.msg = None
    key = os.path.abspath(path)
    pos = Reader(app.ui, book, app.state.book_position(key), app.cfg).run()
    app.state.set_book_position(key, pos)
    app.state.touch(key)
    app.state.save()
    app._save_cfg()
    app.scr.clear()
