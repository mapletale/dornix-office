"""The office: the home screen, starting programs and moving between them, one terminal for all."""

import curses
import importlib
import os
import shutil
import subprocess
import sys
import tempfile
import time

from ded import calc, config
from ded.app import (App as Ded, _ensure_utf8_locale, _win_restore_console, _win_utf8_console)
from ded.calcpad import CalcPad, fits as calcpad_fits
from ded.i18n import N_, _, get_language, set_language
from ded.keys import KeyReader
from ded.textutil import display_width
from ded.ui import _wrap, clip

from . import calendars, formats, icons, numfmt, settings
from .base import FormatError, OfficeApp, draw_menubar, ext_of
from .palette import OfficePalette
from .recover import Copies
from .widgets import CLICK, pad

# name: (module, class, title, what it is for)
PROGRAMS = {
    "writer": ("writer", "Writer", "Dornix Editor (DED)", N_("Letters, notes and documents: Word, LibreOffice, RTF, PDF, any text")),
    "sheets": ("sheets", "Sheets", N_("Sheets"), N_("Calculations, lists, charts: Excel, LibreOffice, CSV")),
    "base": ("database", "Database", N_("Database"), N_("Card files: forms, filters, reports, mail merge")),
    "slides": ("slides", "Slides", N_("Slides"), N_("Presentations: PowerPoint, Markdown, full-screen show")),
    "calendar": ("calendars", "Calendar", N_("Calendar"), N_("Meetings, birthdays, tasks and reminders")),
    "contacts": ("contacts", "Contacts", N_("Contacts"), N_("Address book: vCard, labels, letters")),
}
TOOLS = [
    ("templates", N_("Templates"), N_("Ready documents: letter, resume, budget, invoice, loan...")),
    ("calc", N_("Calculator"), N_("With a history; the answer goes to the clipboard")),
    ("read_book", N_("Book reader"), N_("FB2, EPUB, DOCX, ODT, TXT, HTML, Markdown")),
]
SHORT = {               # in a tile there are 16 columns for it
    "writer": N_("Texts, documents"), "sheets": N_("Tables, charts"), "base": N_("Cards, reports"),
    "slides": N_("Presentations"), "calendar": N_("Plans, tasks"), "contacts": N_("Address book"),
    "templates": N_("Ready documents"), "calc": N_("With a history"), "read_book": "FB2, EPUB",
}
PROGRAM_KEYS = {"writer": "F2", "sheets": "F4", "base": "F5", "slides": "F6", "calendar": "F7", "contacts": "F8",
                "templates": "F9", "calc": "Alt+="}
COLUMNS = 3             # of tiles on the home screen
# files that a program opens, besides OPEN of its class: known without loading the program
FILES = formats.FILES
BOOKS = (".fb2", ".epub")


class Office:
    # ded's own code, unchanged
    for _n in ("_catch_hangup", "_catch_windows_close", "_tty_write", "_bracketed_paste", "_setup_mouse",
               "_set_cursor_shape"):
        locals()[_n] = Ded.__dict__[_n]
    del _n

    def __init__(self, files=(), program=None, args=None):
        self.files, self.program, self.args = list(files), program, args
        self.cfg = config.load_config()
        self.opt = settings.load()
        lang = settings.first_language()
        if lang:
            self.cfg["language"] = lang
        self.state = config.State()
        self.copies = Copies()
        self.pal = OfficePalette()
        self.clip = ("", None)
        self.apps = {}
        self.next = None
        self.current = None
        self.stopped = False
        self.cursor_shape = None
        self._ticked = 0
        self._reminded = set()
        self._language()

    def _language(self):
        set_language(self.cfg["language"])
        comma = get_language() in ("ru", "fr")
        money = {"ru": "₽", "fr": "€"}.get(get_language(), "$")
        numfmt.configure(self.opt["decimal"] or ("," if comma else "."), self.opt["currency"] or money)

    # ================================================================ start and end
    def run(self):
        _ensure_utf8_locale()
        os.environ.setdefault("ESCDELAY", "25")
        cp = _win_utf8_console()
        try:
            curses.wrapper(self._main)
        except SystemExit:
            raise
        except BaseException:
            self._emergency_save()
            raise
        finally:
            for app in self.apps.values():
                if app.NAME == "writer":
                    app.copies.close()
            self.copies.close()
            _win_restore_console(cp)
            try:
                self.state.save()
            except Exception:
                pass

    def _emergency_save(self):
        """Keep what is not saved. The copies are offered on the next start."""
        kept = 0
        for app in self.apps.values():
            if app.NAME == "writer":
                app._emergency_save()
                continue
            for d in app.docs:
                try:
                    if d.modified:
                        app._write_copy(d)
                        kept += 1
                except Exception:
                    pass
        if kept:
            try:
                sys.stderr.write(_("Dornix Office has stopped. Unsaved documents are kept, "
                                   "start it again to restore them.") + "\n")
            except (OSError, ValueError):
                pass

    def _last_words(self):
        self._emergency_save()
        try:
            self.state.save()
        except Exception:
            pass

    def _main(self, scr):
        self.scr = scr
        self._catch_hangup()
        curses.raw()
        curses.noecho()
        scr.keypad(True)
        scr.idcok(False)            # see ded: terminals leave cells of a wrong color
        scr.idlok(False)
        try:
            curses.set_escdelay(25)
        except AttributeError:
            pass
        if curses.has_colors():
            curses.start_color()
            try:
                curses.use_default_colors()
            except curses.error:
                pass
        self.pal.apply(self.cfg["theme"], self.cfg["bold"])
        self.keys = KeyReader(scr)
        self._setup_mouse()
        self._bracketed_paste(True)
        try:
            self.home = Home(self)
            self.home.first = self._start
            self._switching()
        finally:
            self._bracketed_paste(False)
            self.cursor_shape = "?"
            self._set_cursor_shape(None)
            if self.cfg["mouse"]:
                self._tty_write("\x1b[?1002l")

    def _start(self):
        """Open what was asked for on the command line."""
        app = None
        if self.program:
            app = self.app(self.program)
        chosen = app                    # without a program every file goes to its own one
        line = None
        for f in self.files:
            if f[:1] == "+" and f[1:].isdigit():
                line = int(f[1:])
                continue
            base, _colon, num = f.rpartition(":")
            if num.isdigit() and not os.path.exists(f) and os.path.exists(base):
                f, line = base, int(num)
            app = self.open(f, chosen) or app
        if line and app is not None and app.NAME == "writer" and app.docs:
            app.doc.goto_line(line)
        if self.program and not self.files:
            self.start(self.program, self.home)
        elif app is not None and app.docs:
            self.home.leave(app)
        if not self.stopped:
            self._recover()

    def _switching(self):
        app = self.home
        while not self.stopped:
            self.current = app
            self.keys.app = app
            app.running = True
            self.next = None
            app.loop()
            if app.closed and self.apps.get(app.NAME) is app:
                del self.apps[app.NAME]
            app = self.next or self.home
        self.current = None

    def _recover(self):
        """Offer documents that were left by a crash."""
        found = [c for c in self.copies.all() if not self.copies.alive(c)]
        found = [c for c in found if c.about().get("app") in PROGRAMS]
        if not found:
            return
        app = self.next or self.home
        names = [os.path.basename(c.about().get("path") or "") or c.about().get("title") or _("Untitled")
                 for c in found]
        r = app.ui.confirm(_("Recovery"), _("Unsaved documents were found:\n%s\nRestore them?") %
                           "\n".join(names[:6] + ["..."] * (len(names) > 6)),
                           app.RECOVER, cancel=None, sudden=True)
        if r is None:
            return app.message(_("Kept, you will be asked again next time"))
        for c in found:
            if not r:
                self.copies.drop(c)
                continue
            prog = self.app(c.about()["app"])
            try:
                prog.restore(c)
                self.home.leave(prog)
            except Exception as e:      # keep the copy: another version may read it
                app.message(_("Error: %s") % e, error=True)

    # ================================================================ programs
    def app(self, name):
        """The program, started if it is not running."""
        if name not in self.apps:
            module, cls = PROGRAMS[name][:2]
            self.apps[name] = getattr(importlib.import_module("." + module, __package__), cls)(self)
        return self.apps[name]

    def start(self, name, asker):
        """Show a program; a new one gets an empty document."""
        app = self.app(name)
        app.begin()
        if app is not asker:
            asker.leave(app)

    def switch(self, asker):
        """The next open program; from the last one back to the home screen."""
        ring = [self.home] + [self.apps[n] for n in PROGRAMS if n in self.apps]
        app = ring[(ring.index(asker) + 1) % len(ring)]
        if app is not asker:
            asker.leave(app)

    def open(self, path, asker):
        """Open a file in the program for it. asker: the program that wants it."""
        path = os.path.abspath(os.path.expanduser(path))
        if os.path.isdir(path):
            path = (asker or self.home).ui.file_dialog(_("Open file"), path)
            if not path:
                return None
        ext = ext_of(path)
        if ext in BOOKS and os.path.exists(path):
            from .writer import read_book
            read_book(asker or self.home, path)
            return None
        program = formats.about(path)[0]
        if asker is not None and ext in asker.OPEN and program in (None, asker.NAME, FILES.get(ext)):
            app = asker
        else:
            app = self.app(program or "writer")
        app.open_path(path)
        if not app.docs:
            self.apps.pop(app.NAME, None)       # nothing was opened: do not leave an empty program
            if app.NAME == "writer":
                app.copies.close()
            return None
        if asker is not None and app is not asker:
            asker.leave(app)
        return app

    def new_text(self, asker, title, text):
        """Show a text made by another program in the text editor."""
        app = self.app("writer")
        app.new_text(text)
        app.message(title)
        if app is not asker:
            asker.leave(app)

    def choose_recent(self, asker):
        paths = list(self.state.recent)
        if not paths:
            asker.message(_("No recent files"))
            return None
        i = asker.ui.choose(_("Recent files"), [short(p) for p in paths], filterable=True)
        return None if i is None else paths[i]

    def ask_exit(self, asker):
        """Leave the office, asking about everything that is not saved."""
        for app in list(self.apps.values()):
            if not app.may_quit():
                if app is not asker:
                    asker.leave(app)
                return
        for app in self.apps.values():
            app.shut()
        self.stopped = True
        asker.running = False

    def new_language(self):
        self._language()
        self.home.menus = self.home._build_menus()
        for app in self.apps.values():
            app.menus = app._build_menus()
            app.language_changed()

    def set_option(self, name, value):
        self.opt[name] = value
        settings.save(self.opt)
        self._language()

    # ================================================================ services
    def calculator(self, app):
        """ded's calculator. Return the answer to insert, or None."""
        history = self.state.get_history("calc")
        if calcpad_fits(app.ui):
            window = CalcPad(app.ui, "", history)
            r = window.run()
            for e in window.used:
                self.state.add_history("calc", e)
            if r is None:
                return None
            if r[0] == "copy":
                app.set_clip(r[1])
                app.message(_("Copied: %s") % r[1])
                return None
            return r[1]
        expr = app.ui.prompt(_("Calculator"), _("&Expression (+ - * / ^ %, sqrt, sin, pi...):"), "", history=history)
        if not expr:
            return None
        self.state.add_history("calc", expr)
        try:
            v, comma = calc.evaluate(expr)
            return calc.fmt(v, comma)
        except calc.CalcError:
            app.message(_("Cannot calculate: %s") % expr, error=True)
            return None

    def to_pdf(self, data, ext):
        """Convert a document to PDF with LibreOffice."""
        return convert(data, ext, ".pdf")

    def tick(self, app):
        """Once a second or so while nobody types: reminders."""
        if not self.opt["reminders"] or time.monotonic() - self._ticked < 10:
            return
        self._ticked = time.monotonic()
        for key, text in calendars.due(self):
            if key not in self._reminded:
                self._reminded.add(key)
                curses.beep()
                app.ui.confirm(_("Reminder"), text, ((_("&OK"), True),), cancel=True, sudden=True)


def convert(data, ext, to):
    """Convert a document with LibreOffice if there is one."""
    from ded.export import office_binary
    office = office_binary()
    if not office:
        raise FormatError(_("This needs LibreOffice (soffice), and it is not installed."))
    tmp = tempfile.mkdtemp(prefix="dornix-")
    try:
        src = os.path.join(tmp, "document" + ext)
        with open(src, "wb") as f:
            f.write(data)
        profile = "file://" + tmp.replace("\\", "/") + "/profile"
        subprocess.run([office, "-env:UserInstallation=" + profile, "--headless", "--convert-to", to[1:],
                        "--outdir", tmp, src],
                       stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=120)
        with open(os.path.join(tmp, "document" + to), "rb") as f:
            return f.read()
    except (OSError, subprocess.SubprocessError):
        raise FormatError(_("Conversion failed."))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def short(path):
    home = os.path.expanduser("~")
    return "~" + path[len(home):] if path.startswith(home + os.sep) else path


class Home(OfficeApp):
    """The first screen: programs, recent files, today."""

    NAME = "home"
    TITLE = "Dornix Office"
    FKEYS = [("1", N_("Help"), "help"), ("2", "DED", "p_writer"), ("3", N_("Open"), "open"),
             ("4", N_("Sheets"), "p_sheets"), ("5", N_("Cards"), "p_base"), ("6", N_("Slides"), "p_slides"),
             ("7", N_("Dates"), "p_calendar"), ("8", N_("People"), "p_contacts"), ("9", N_("Samples"), "templates"),
             ("10", N_("Menu"), "menu")]
    KEYS = {"F2": "p_writer", "F4": "p_sheets", "F5": "p_base", "F6": "p_slides", "F7": "p_calendar",
            "F8": "p_contacts", "F9": "templates", "C-n": "templates", "C-s": "p_writer", "C-w": "exit_office",
            "M-x": "exit_office", "C-q": "exit_office", "S-F10": "exit_office", "C-f": "recent", "M-0": "window_list"}
    MENU_ALT = ["f", "p", "v", "h"]

    def __init__(self, office):
        super().__init__(office)
        self.pane = 0               # 0: programs, 1: recent files
        self.sel = [0, 0]
        self.top = 0
        self.first = None
        self.zones = []
        self.tiles = False

    def items(self):
        out = [(n, _(t), _(about)) for n, (_m, _c, t, about) in PROGRAMS.items()]
        return out + [(cmd, _(t), _(about)) for cmd, t, about in TOOLS]

    def all_menus(self):
        return [
            (_("&File"), [
                (_("&New from a template..."), "F9", "templates"), (_("&Open..."), "F3", "open"),
                (_("&Recent files..."), "", "recent"), (_("Open &book..."), "", "read_book"), None,
                (_("Open &windows..."), "M-0", "window_list"), None,
                (_("E&xit Dornix Office"), "M-x", "exit_office")]),
            (_("&Programs"), [
                (_("Dornix &Editor (DED)"), "F2", "p_writer"), (_("&Spreadsheet"), "F4", "p_sheets"),
                (_("&Database"), "F5", "p_base"), (_("&Presentation"), "F6", "p_slides"),
                (_("&Calendar"), "F7", "p_calendar"), (_("C&ontacts"), "F8", "p_contacts"), None,
                (_("C&alculator..."), "M-=", "calc")]),
            (_("&View"), self.view_items() + [
                None, (_("&Decimal point or comma..."), "", "decimal"), (_("C&urrency..."), "", "currency"),
                (_("First day of the &week..."), "", "first_day"), (_("&Reminders"), "", "toggle_reminders")]),
            self.help_menu(),
        ]

    def checked(self):
        return {"toggle_reminders": self.office.opt["reminders"]}

    def loop(self):
        if self.first is not None:
            first, self.first = self.first, None
            self.draw()
            self._safely(first)
        super().loop()

    # ================================================================ drawing
    def draw_body(self, y, h, W):
        for i in range(h):
            self.ui.fill(y + i, 0, W, self.pal["text"])
        self.zones = []
        self.tiles = W >= 80 and h >= 19
        if self.tiles:
            top = self._draw_tiles(y, h, W)
            left = max(36, W * 2 // 5)
            self._draw_today(y + top, 0, h - top, left)
            self._draw_recent(y + top, left, h - top, W - left)
            return None
        wide = W >= 70
        lw = max(33, min(38, W * 2 // 5)) if wide else W
        self._draw_list(y, h, lw)
        if wide:
            th = min(max(5, len(calendars.today(self.office, time.localtime())) + 2), max(5, h // 2))
            self._draw_today(y, lw, th, W - lw)
            self._draw_recent(y + th, lw, h - th, W - lw)
        return None

    def _open_mark(self, name):
        """How many documents the program has open, * - not saved."""
        app = self.office.apps.get(name)
        if app is None or not app.docs:
            return ""
        return "●" + (str(len(app.docs)) if len(app.docs) > 1 else "") + (
            "*" if any(d.buf.modified for d in app.docs) else "")

    def _draw_tiles(self, y, h, W):
        """The programs with big icons, three in a row. Return the height."""
        p, ui = self.pal, self.ui
        items = self.items()
        air = 1 if h >= 30 else 0       # empty lines around a tile, if there is room
        step = 4 + air
        height = 3 * step + 2 + air
        self._box(y, 0, height, W, _("Programs"), self.pane == 0)
        more = (W - 80) // 3            # the first column has the longest name
        for i, (name, title, _about) in enumerate(items):
            col = i % COLUMNS
            x = 1 + (0 if col == 0 else 28 + more + (col - 1) * (25 + more))
            w = 27 + more if col == 0 else 24 + more
            yy = y + 1 + air + i // COLUMNS * step
            on = i == self.sel[0] and self.pane == 0
            a = p["list_sel"] if on else p["text"]
            for k in range(3):
                ui.fill(yy + k, x, w, a)
                self.zones.append((yy + k, x, x + w, 0, i))
            icons.draw(ui, yy, x, name)
            tx, tw = x + icons.WIDTH + 1, w - icons.WIDTH - 1
            ui.put(yy, tx, title, a if on else p["syn_tag"], tw)
            ui.put(yy + 1, tx, _(SHORT[name]), a if on else p["special"], tw)
            key = PROGRAM_KEYS.get(name)
            n = ui.put(yy + 2, tx, "%d" % (i + 1) + (" · " + key if key else ""), a if on else p["linenum"], tw)
            ui.put(yy + 2, tx + n + 2, self._open_mark(name), a if on else p.mix("green", None, "text"), tw - n - 2)
        about = items[self.sel[0]][2] if self.pane == 0 else _("Enter - open   Del - remove from the list")
        ui.put(y + height - 2, 2, clip(about, W - 4)[0], p["special"])
        return height

    def _draw_list(self, y, h, lw):
        """The programs one under another: for a small window."""
        p, ui = self.pal, self.ui
        items = self.items()
        self._box(y, 0, h, lw, _("Programs"), self.pane == 0)
        first = max(0, min(self.sel[0] - (h - 3), len(items) - (h - 2)))     # the chosen one is always seen
        yy = y + 1
        for i, (name, title, _about) in enumerate(items):
            if i < first:
                continue
            if yy >= y + h - 1:
                break
            on = i == self.sel[0] and self.pane == 0
            a = p["list_sel"] if on else p["text"]
            ui.fill(yy, 1, lw - 2, a)
            ui.put(yy, 2, "%d" % (i + 1), a if on else p["linenum"])
            icons.draw_small(ui, yy, 4, name)
            ui.put(yy, 9, title, a, lw - 11)
            mark = self._open_mark(name)
            ui.put(yy, lw - 2 - display_width(mark), mark, a if on else p.mix("green", None, "text"))
            self.zones.append((yy, 1, lw - 1, 0, i))
            yy += 1
        rows = _wrap(items[self.sel[0]][2] if self.pane == 0 else "", lw - 6)
        if len(rows) < y + h - 1 - yy:
            for i, line in enumerate(rows):
                ui.put(y + h - 1 - len(rows) + i, 3, line, p["special"])

    def _draw_today(self, y, x, h, w):
        p, ui = self.pal, self.ui
        now = time.localtime()
        lines = calendars.today(self.office, now)
        self._box(y, x, h, w, "%s, %s" % (_("Today"), calendars.long_date(now)), False)
        folded = [(row, color) for text, color in lines for row in _wrap(text, w - 4)]
        lines = folded if len(folded) <= h - 2 else lines
        for i in range(min(h - 2, len(lines))):
            text, color = lines[i]
            if i == h - 3 and len(lines) > h - 2:
                text, color = _("and %d more...") % (len(lines) - i), "gray"
            ui.put(y + 1 + i, x + 2, clip(text, w - 4)[0], p.mix(color, None, "text"))
            self.zones.append((y + 1 + i, x + 1, x + w - 1, 2, 0))

    def _draw_recent(self, y, x, h, w):
        p, ui = self.pal, self.ui
        recent = self.office.state.recent
        self._box(y, x, h, w, _("Recent files"), self.pane == 1)
        n = h - 2
        self.sel[1] = max(0, min(self.sel[1], len(recent) - 1))
        self.top = max(0, min(self.top, len(recent) - n))
        if self.sel[1] < self.top:
            self.top = self.sel[1]
        elif self.sel[1] >= self.top + n:
            self.top = self.sel[1] - n + 1
        if not recent:
            for i, line in enumerate(_wrap(_("Files that you open or save will be listed here. "
                                             "F9 - ready templates, F3 - open a file."), w - 6)[:n]):
                ui.put(y + 1 + i, x + 3, line, p["special"])
        nw = min(max([display_width(os.path.basename(f)) for f in recent] or [0]), (w - 10) * 3 // 5)
        for i in range(n):
            j = self.top + i
            if j >= len(recent):
                break
            on = self.pane == 1 and j == self.sel[1]
            a = p["list_sel"] if on else p["text"]
            ui.fill(y + 1 + i, x + 1, w - 2, a)
            icons.draw_small(ui, y + 1 + i, x + 1, self._program_of(recent[j]))
            folder, name = os.path.split(short(recent[j]))
            ui.put(y + 1 + i, x + 6, pad(name, nw), a)
            ui.put(y + 1 + i, x + 8 + nw, clip(folder, w - 10 - nw)[0], a if on else p["linenum"])
            self.zones.append((y + 1 + i, x + 1, x + w - 1, 1, j))

    @staticmethod
    def _program_of(path):
        """By the name only: a list is drawn often, and a file may be on a slow disk."""
        ext = ext_of(path)
        return "read_book" if ext in BOOKS else FILES.get(ext) or "writer"

    def _box(self, y, x, h, w, title, on):
        p = self.pal
        self.ui.frame(y, x, h, w, title, attr=p["text"], border_attr=p["special" if not on else "linenum_cur"],
                      title_attr=p["linenum_cur"] if on else p["syn_tag"], shadow=False)

    def status_left(self):
        return _("Enter - start   Tab - recent files   1-9 - program   F10 - menu")

    # ================================================================ keys
    def on_key(self, k):
        n = len(self.items()) if self.pane == 0 else len(self.office.state.recent)
        sel = self.sel[self.pane]
        if self.tiles and self.pane == 0 and k in ("Up", "Down", "Left", "Right"):
            i = sel + {"Up": -COLUMNS, "Down": COLUMNS, "Left": -1, "Right": 1}[k]
            if 0 <= i < n:
                self.sel[0] = i
            elif k == "Down" and self.office.state.recent:
                self.pane = 1           # the files are below the programs
        elif self.tiles and k == "Up" and self.pane == 1 and sel == 0:
            self.pane = 0
        elif k in ("Up", "Down"):
            self.sel[self.pane] = (sel + (1 if k == "Down" else -1)) % n if n else 0
        elif k in ("Home", "PgUp"):
            self.sel[self.pane] = 0
        elif k in ("End", "PgDn"):
            self.sel[self.pane] = max(0, n - 1)
        elif k in ("Tab", "S-Tab", "Left", "Right"):
            self.pane = 1 - self.pane if self.office.state.recent else 0
        elif k == "Enter":
            self._go()
        elif k == "Del" and self.pane == 1 and n:
            del self.office.state.recent[sel]
        elif isinstance(k, str) and len(k) == 1 and "1" <= k <= "9":
            if int(k) <= len(self.items()):
                self.pane, self.sel[0] = 0, int(k) - 1
                self._go()
        else:
            return False
        return True

    def on_click(self, y, x, bs):
        if not bs & CLICK:
            return
        for yy, x1, x2, pane, i in self.zones:
            if yy == y and x1 <= x < x2:
                if pane == 2:
                    return self.office.start("calendar", self)
                self.pane, self.sel[pane] = pane, i
                self.draw()
                return self._go()

    def on_wheel(self, step, y, x):
        self.on_key("Down" if step > 0 else "Up")

    def _go(self):
        if self.pane == 1:
            path = self.office.state.recent[self.sel[1]]
            if not os.path.exists(path):
                self.message(_("File not found: %s") % path, error=True)
                return
            self.office.open(path, self)
            return
        name = self.items()[self.sel[0]][0]
        if name in PROGRAMS:
            self.office.start(name, self)
        else:
            self.execute(name)

    # ================================================================ commands
    for _n in PROGRAMS:
        locals()["cmd_p_" + _n] = lambda self, name=_n: self.office.start(name, self)
    del _n

    def execute(self, cmd):
        """The keys are the same as in the programs, but there is no document here to undo or to save."""
        if cmd not in ("undo", "redo", "save", "save_as", "close", "print"):
            super().execute(cmd)

    def new_doc(self):
        """ded makes a text here when a dialog needs a background; this screen is one."""

    def cmd_quit(self):
        self.office.ask_exit(self)

    def cmd_home(self):
        pass

    def may_quit(self):
        return True

    def cmd_templates(self):
        from . import templates
        templates.choose(self)

    def cmd_read_book(self):
        path = self.ui.file_dialog(_("Open book"), os.getcwd())
        if path:
            from .writer import read_book
            read_book(self, path)

    def cmd_window_list(self):
        rows = [(app, d) for app in self.office.apps.values() for d in app.docs]
        if not rows:
            return self.message(_("Nothing is open yet"))
        i = self.ui.choose(_("Windows"), ["%s  %s%s" % (pad(_(PROGRAMS[a.NAME][2]), 20), "* " if d.buf.modified else "  ",
                                                       d.buf.path or d.buf.name) for a, d in rows])
        if i is not None:
            rows[i][0].show_doc(rows[i][1])
            self.leave(rows[i][0])

    def _option(self, title, name, items):
        values = [v for v, _l in items]
        cur = self.office.opt[name]
        i = self.ui.choose(title, [lb for _v, lb in items], values.index(cur) if cur in values else 0)
        if i is not None:
            self.office.set_option(name, values[i])

    def cmd_decimal(self):
        self._option(_("Decimal point or comma"), "decimal",
                     [("", _("As usual in the language of the interface")), (".", "1234.56"), (",", "1234,56")])

    def cmd_currency(self):
        self._option(_("Currency"), "currency",
                     [("", _("As usual in the language of the interface"))] +
                     [(c, c) for c in ("₽", "€", "$", "£", "₴", "₸", "Br", "₾", "֏", "₺", "¥", "CHF", "zł")])

    def cmd_first_day(self):
        self._option(_("First day of the week"), "first_weekday", [(0, _("Monday")), (6, _("Sunday")), (5, _("Saturday"))])

    def cmd_toggle_reminders(self):
        self.office.set_option("reminders", not self.office.opt["reminders"])


__all__ = ["Office", "PROGRAMS", "FILES", "convert", "draw_menubar", "short"]
