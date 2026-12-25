"""What all office programs share: documents, menus, saving, recovery, switching.

ded's App is one editor window. Its menus, questions about files and passwords do not depend on
text, so they are taken from there: every program of the office behaves like the editor.
"""

import errno
import os
import time

from ded import clipboard, config, crypt
from ded.app import BIND as DED_BIND, App as Ded
from ded.buffer import DamagedFile, stamp, store, write_private
from ded.i18n import LANGUAGES, _, get_language, set_language
from ded.keys import BUTTON5
from ded.textutil import display_width
from ded.themes import THEME_ORDER, THEMES
from ded.ui import clip, clip_left, hot_match, parse_hot

from . import __version__
from .history import History
from .widgets import CLICK, OfficeUI

CANCEL = object()


class FormatError(ValueError):
    """The file is not what its name says, or is damaged."""


class FileDoc(History):
    """A document in a file. It has the names that ded gives to its text buffer, so ded's
    questions about files work with it."""

    EXT = ""                # the usual extension
    kind = ""               # name of the program, for recovery copies

    def __init__(self, path=None):
        super().__init__()
        self.path = path
        self.title = None           # name of a new document
        self.lock = self.disk_lock = None
        self.stamp = None
        self.readonly = False
        self.lossy = False          # what saving would throw away: a text for the question
        self.copy = self.copied = None
        self.allowed = set()        # losses the person has agreed to

    @property
    def buf(self):
        return self

    @property
    def name(self):
        if self.path:
            return os.path.basename(self.path)
        return self.title or _("Untitled")

    # to be written by each program
    def load(self, data, ext):
        """Take the content of a file."""
        raise NotImplementedError

    def dump(self, ext):
        """The content as bytes for a file with this extension."""
        raise NotImplementedError

    def losses(self, ext):
        """What this format cannot keep, or None."""
        return None

    def is_empty(self):
        return False

    def open(self, path, unlock=None):
        with open(path, "rb") as f:
            mark = stamp(path)
            data = f.read()
        lock = None
        from . import formats
        protected = unlock is not None and formats.is_locked(data)
        if protected or unlock is not None and crypt.is_encrypted(data):
            data, lock = unlock(data)
        try:
            self.load(data, ext_of(path))
        except (FormatError, OSError, MemoryError):
            raise
        except Exception as e:      # a damaged file can break any reader in any way
            raise FormatError(str(e) or type(e).__name__)
        if protected:
            self.lossy = ", ".join(x for x in (self.lossy, _("the password of the file")) if x)
        self.forget_history()
        self.path, self.stamp = path, mark
        self.lock = self.disk_lock = lock
        self.readonly = not os.access(path, os.W_OK)


def ext_of(path):
    """The extension; "budget.xlsx.age" is a workbook."""
    base, ext = os.path.splitext(path.lower())
    return os.path.splitext(base)[1] if ext == ".age" else ext


class OfficeApp:
    NAME = ""               # short name, also of the command line
    TITLE = ""              # shown in the menu bar and on the home screen
    DOC = None              # class of documents, None if the program has no files
    OPEN = ()               # extensions it opens
    SAVE = ()               # [(extension, name)] it can save
    FKEYS = []
    KEYS = {}
    BASE_KEYS = {
        "F1": "help", "F2": "save", "C-s": "save", "S-F2": "save_as", "F3": "open", "C-o": "open",
        "F6": "next_doc", "S-F6": "prev_doc", "F10": "menu", "M-x": "quit", "C-q": "quit", "S-F10": "quit",
        "C-n": "new", "C-w": "close", "C-z": "undo", "C-y": "redo", "C-p": "print",
        "C-c": "copy", "C-Ins": "copy", "C-x": "cut", "S-Del": "cut", "C-v": "paste", "S-Ins": "paste",
        "M-q": "home", "F11": "home", "C-F6": "next_app", "M-=": "calc", "C-F9": "calc",
        "F7": "find", "C-f": "find", "S-F7": "find_next", "C-l": "find_next", "C-r": "replace",
    }
    MENU_ALT = []

    # ded's own code, unchanged
    for _n in ("run_menu", "draw_fkeys", "message", "_busy", "_password_form", "_tell",
               "cmd_password", "_set_password", "_password_kept", "_remove_password", "_drop_old_copies",
               "_new_file", "_not_saved", "_write_over", "_ask_int", "_changed_on_disk", "_available",
               "_set_cursor_shape", "_tty_write", "_setup_mouse", "_toggle_cfg", "_save_cfg", "_may_leave",
               "cmd_next_doc", "cmd_prev_doc", "RECOVER"):
        locals()[_n] = Ded.__dict__[_n]
    del _n
    CURSORS = Ded.CURSORS
    _start_locks = None
    recording = None

    def __init__(self, office):
        self.office = office
        self.ui = OfficeUI(self)
        self.docs = []
        self.active = 0
        self.running = True
        self.closed = False
        self.msg = None
        self.msg_time = 0
        self.menu_x = []
        self.fkey_x = []
        self.tab_x = []
        self.tabs_y = None
        self.last_autosave = time.monotonic()
        self._copy_time = 0
        self.last_find = ""
        self.cursor_shape = None
        self.bind = dict(self.BASE_KEYS)
        self.bind.update(self.KEYS)
        self.menus = self._build_menus()

    # shared by all programs of the office
    scr = property(lambda self: self.office.scr)
    pal = property(lambda self: self.office.pal)
    keys = property(lambda self: self.office.keys)
    cfg = property(lambda self: self.office.cfg)
    state = property(lambda self: self.office.state)
    copies = property(lambda self: self.office.copies)

    @property
    def doc(self):
        return self.docs[self.active] if self.docs else None

    @property
    def panes(self):
        return self.docs            # ded asks only if there are any

    def show_doc(self, doc):
        self.active = self.docs.index(doc)

    # ================================================================ menus
    def _build_menus(self):
        menus = [("≡", self.office_menu())]
        for title, items in self.all_menus():
            out = [it for it in items if it is None or self._available(it[2])]
            menus.append((title, out))
        return menus

    def office_menu(self):
        return office_menu()

    def all_menus(self):
        return []

    def file_menu(self, *extra):
        items = [(_("&New"), "C-n", "new"), (_("&Open..."), "F3", "open"), (_("&Recent files..."), "", "recent"),
                 None, (_("&Save"), "F2", "save"), (_("Save &as..."), "S-F2", "save_as"),
                 (_("Encr&ypt with password..."), "", "password"), None]
        items += extra
        items += [(_("&Print..."), "C-p", "print"), None,
                  (_("&Close window"), "C-w", "close"), (_("E&xit"), "M-x", "quit")]
        return _("&File"), items

    def view_items(self):
        return [(_("&Function key bar"), "", "toggle_fkeys"), (_("Color &theme..."), "", "theme"),
                (_("&Mouse"), "", "toggle_mouse"), (_("B&old fonts"), "", "toggle_bold"),
                (_("&Language..."), "", "language")]

    def window_menu(self, *extra):
        return _("&Window"), [(_("&Next"), "F6", "next_doc"), (_("&Previous"), "S-F6", "prev_doc"),
                              (_("&List of windows..."), "M-0", "window_list")] + list(extra)

    def help_menu(self):
        return _("&Help"), [(_("&Keys"), "F1", "help"), (_("&About"), "", "about")]

    def _menu_for_alt(self, ch):
        for i, (title, _items) in enumerate(self.menus):
            t, hi = parse_hot(title)
            if hi >= 0 and hot_match(ch, t[hi]):
                return i
        if ch in self.MENU_ALT:
            return self.MENU_ALT.index(ch) + 1
        return None

    def checked(self):
        """{command: is it on} for the check marks in the menus."""
        return {}

    def _checked(self, cmd):
        base = {"toggle_fkeys": self.cfg["fkey_bar"], "toggle_mouse": self.cfg["mouse"],
                "toggle_bold": self.cfg["bold"], "password": bool(self.doc and self.doc.lock)}
        if cmd in base:
            return base[cmd]
        return self.checked().get(cmd)

    # ================================================================ drawing
    def layout(self):
        """The window of the program itself: self.y0, self.h0."""
        H, W = self.scr.getmaxyx()
        self.tabs_y = 1 if len(self.docs) > 1 else None
        self.fkey_y = H - 1 if self.cfg["fkey_bar"] else None
        self.status_y = H - 1 - (1 if self.cfg["fkey_bar"] else 0)
        self.y0 = 2 if self.tabs_y else 1
        self.h0 = max(1, self.status_y - self.y0)
        return H, W

    def draw(self, show_cursor=True):
        H, W = self.layout()
        if self.DOC and not self.docs:          # while the first file is being opened
            self.scr.erase()
            self.draw_menubar(W)
            return self.scr.refresh()
        if H < 8 or W < 30:
            self.scr.erase()
            self.ui.put(0, 0, _("Window too small"), 0)
            self.scr.refresh()
            return
        self.draw_menubar(W)
        if self.tabs_y is not None:
            self.draw_tabs(W)
        cursor = self.draw_body(self.y0, self.h0, W)
        self.draw_status(W)
        if self.fkey_y is not None:
            self.draw_fkeys(W)
        if show_cursor:
            self._set_cursor_shape(self.cfg["cursor"])
            self.ui.refresh(cursor)

    def draw_menubar(self, W):
        draw_menubar(self, W, _(self.TITLE))

    def draw_tabs(self, W):
        p = self.pal
        y = self.tabs_y
        self.ui.fill(y, 0, W, p["tabs"])
        labels = [" %d:%s%s " % (i + 1, d.name, "*" if d.modified else "") for i, d in enumerate(self.docs)]
        start = 0
        while sum(display_width(s) + 1 for s in labels[start:self.active + 1]) > W and start < self.active:
            start += 1
        x = 0
        self.tab_x = []
        for i in range(start, len(labels)):
            n = self.ui.put(y, x, labels[i], p["tab_active"] if i == self.active else p["tabs"])
            self.tab_x.append((x, x + n, self.docs[i]))
            x += n
            self.ui.put(y, x, "│", p["tabs"])
            x += 1
            if x >= W:
                break

    def draw_body(self, y, h, W):
        """Draw the program's window; return the place of the cursor or None."""

    def status_parts(self):
        """[(text, role)] for the right side of the status bar."""
        return []

    def status_left(self):
        d = self.doc
        if d is None:
            return ""
        name = d.path or d.name
        home = os.path.expanduser("~")
        return "~" + name[len(home):] if name.startswith(home + os.sep) else name

    def draw_status(self, W):
        p = self.pal
        y = self.status_y
        self.ui.fill(y, 0, W, p["status"])
        parts = list(self.status_parts())
        d = self.doc
        if d is not None and d.lock is not None:
            parts.append((_(" CRYPT "), "status_acc"))
        while parts and sum(display_width(t) for t, _r in parts) > W * 2 // 3:
            parts.pop(0)
        right = sum(display_width(t) for t, _r in parts)
        room = W - right - 2
        if self.msg:
            text, err = self.msg
            self.ui.put(y, 1, clip(text, room)[0], p["status_mod"] if err else p["status_hi"])
        else:
            x = 1
            if d is not None and d.modified:
                x += self.ui.put(y, x, _(" MOD "), p["status_mod"]) + 1
            if d is not None and d.readonly:
                x += self.ui.put(y, x, _(" READ-ONLY "), p["status_mod"]) + 1
            self.ui.put(y, x, clip_left(self.status_left(), max(1, room - x)), p["status"])
        x = W - right
        for t, role in parts:
            x += self.ui.put(y, x, t, p[role])

    # ================================================================ main loop
    def loop(self):
        while self.running:
            self.draw()
            k = self.keys.read(1000)
            if k is None:
                self._safely(self.on_idle)
                continue
            self._dispatch(k)
            for _i in range(200):       # keys typed ahead: without drawing in between
                k = self.keys.read(0) if self.running else None
                if k is None:
                    break
                self._dispatch(k)
            self.autosave(typing=True)

    def _safely(self, fn, *args):
        """An error in a command must not take the unsaved work with it."""
        try:
            return fn(*args)
        except Exception as e:
            self.message(_("Error: %s") % (e or type(e).__name__), error=True)
            if os.environ.get("DED_DEBUG"):
                raise

    def _dispatch(self, k):
        if self.msg and time.monotonic() - self.msg_time > 0.3:
            self.msg = None
        self._safely(self.handle, k)

    def handle(self, k):
        if k == "Resize":
            import curses
            curses.update_lines_cols()
            return
        if k == "Mouse":
            return self._mouse()
        if self.on_key(k):
            return
        if isinstance(k, tuple):
            return
        cmd = self.bind.get(k)
        if cmd and hasattr(self, "cmd_" + cmd):
            return self.execute(cmd)
        if k.startswith("M-") and len(k) == 3:
            if k[2].isdigit() and self.docs:
                if k[2] == "0":
                    return self.execute("window_list")
                if int(k[2]) <= len(self.docs):
                    self.show_doc(self.docs[int(k[2]) - 1])
                return
            i = self._menu_for_alt(k[2])
            if i is not None:
                return self.run_menu(i)

    def on_key(self, k):
        """The program's own keys; True if the key was used."""
        return False

    def on_click(self, y, x, bs):
        """A mouse event inside the program's window."""

    def on_wheel(self, step, y, x):
        pass

    def _mouse(self):
        import curses
        from ded.keys import read_mouse
        try:
            _id, mx, my, _z, bs = read_mouse()
        except curses.error:
            return
        if bs & curses.BUTTON4_PRESSED or bs & BUTTON5:
            return self.on_wheel(-1 if bs & curses.BUTTON4_PRESSED else 1, my, mx)
        if bs & CLICK:
            if my == 0:
                for i, (a, b) in enumerate(self.menu_x):
                    if a <= mx < b:
                        return self.run_menu(i)
                return
            if my == self.tabs_y:
                for a, b, d in self.tab_x:
                    if a <= mx < b:
                        self.show_doc(d)
                return
            if my == self.fkey_y:
                for a, b, cmd in self.fkey_x:
                    if a <= mx < b:
                        return self.execute(cmd)
                return
        self.on_click(my, mx, bs)

    def execute(self, cmd):
        fn = getattr(self, "cmd_" + cmd, None)
        if fn is not None:
            return fn()
        self.message(_("Unknown command: %s") % cmd, error=True)

    # ================================================================ commands of every program
    def cmd_home(self):
        self.leave(None)

    def leave(self, app):
        """Show another program (None: the home screen); this one stays open."""
        self.office.next = app
        self.running = False

    def cmd_next_app(self):
        self.office.switch(self)

    def cmd_exit_office(self):
        self.office.ask_exit(self)

    def cmd_menu(self):
        self.run_menu(1)

    def begin(self):
        """The program is started from the home screen: give it something to work on."""
        if not self.docs and self.DOC:
            self.new_doc()

    def may_quit(self):
        """Ask about what is not saved. False: the person has changed their mind."""
        return all(self._may_close(d, _("Exit")) for d in list(self.docs))

    def shut(self):
        """Closed for good: recovery copies are not needed."""
        for d in self.docs:
            self._drop_copy(d)
        self.docs = []
        self.closed = True

    def cmd_quit(self):
        if self.may_quit():
            self.shut()
            self.leave(None)

    def language_changed(self):
        pass

    def cmd_calc(self):
        res = self.office.calculator(self)
        if res is not None:
            self.on_calc(res)

    def on_calc(self, res):
        self.set_clip(res)
        self.message(_("Copied: %s") % res)

    def cmd_undo(self):
        if not self.doc.undo():
            self.message(_("Nothing to undo"))

    def cmd_redo(self):
        if not self.doc.redo():
            self.message(_("Nothing to redo"))

    def cmd_help(self):
        from .helptext import fitted, help_text
        self.ui.view_text(_("Help - keys (Esc - close)"), fitted(help_text(self.NAME, get_language()), self.ui.size()[1] - 8))

    def cmd_about(self):
        from ded import __version__ as ded_version, sysinfo
        rows = sysinfo.collect(self.scr)
        w = max(display_width(_(k)) for k, _v in rows) + 2
        lines = ["Dornix Office %s" % __version__, "Dornix Editor (DED) %s" % ded_version, "",
                 _("System information:")]
        lines += ["  " + _(k).ljust(w) + v for k, v in rows]
        lines += ["", _("Settings: %s") % config.config_dir()]
        self.ui.view_text(_("About Dornix Office"), "\n".join(lines))

    def cmd_language(self):
        codes = [c for c, _n in LANGUAGES]
        i = self.ui.choose("Language / Язык / Langue", [n for _c, n in LANGUAGES], codes.index(get_language()))
        if i is not None:
            self.cfg["language"] = codes[i]
            set_language(codes[i])
            self._save_cfg()
            self.office.new_language()

    def cmd_theme(self):
        cur = THEME_ORDER.index(self.pal.name) if self.pal.name in THEME_ORDER else 0
        i = self.ui.choose(_("Color theme"), [_(THEMES[n]["title"]) for n in THEME_ORDER], cur)
        if i is not None:
            self.cfg["theme"] = THEME_ORDER[i]
            self.pal.apply(THEME_ORDER[i], self.cfg["bold"])
            self._save_cfg()

    def cmd_toggle_bold(self):
        self._toggle_cfg("bold")
        self.pal.apply(self.cfg["theme"], self.cfg["bold"])
        self.scr.clear()

    def cmd_toggle_fkeys(self):
        self._toggle_cfg("fkey_bar")

    def cmd_toggle_mouse(self):
        self._toggle_cfg("mouse")
        self._setup_mouse()

    def cmd_window_list(self):
        items = ["%2d  %s%s" % (i + 1, "* " if d.modified else "  ", d.path or d.name)
                 for i, d in enumerate(self.docs)]
        i = self.ui.choose(_("Windows"), items, self.active)
        if i is not None:
            self.active = i

    # ---------------------------------------------------------------- clipboard
    def set_clip(self, text, payload=None):
        """payload: the same thing with all details, for programs of the office."""
        self.office.clip = (text, payload)
        clipboard.copy(text)

    def get_clip(self):
        """(text, payload): what was copied last, here or in another program."""
        text, payload = self.office.clip
        other = clipboard.paste()
        if other and other != text:
            return other, None
        return text, payload

    # ================================================================ files
    def new_doc(self):
        d = self.DOC()
        self._add(d)
        return d

    def _add(self, d):
        cur = self.doc
        if cur is not None and cur.path is None and not cur.modified and cur.is_empty():
            self.docs[self.active] = d      # an untouched new document gives its place
        else:
            self.docs.append(d)
            self.active = len(self.docs) - 1

    def cmd_new(self):
        self.docs.append(self.DOC())
        self.active = len(self.docs) - 1

    def _folder(self):
        d = self.doc
        return os.path.dirname(os.path.abspath(d.path)) if d is not None and d.path else os.getcwd()

    def _unlock(self, data, name, locks=()):
        """ded's own files, and those that Office or LibreOffice have protected by a password."""
        from . import formats
        if not formats.is_locked(data):
            return Ded._unlock(self, data, name, locks)
        ask = _("\"%s\" is protected by a password.") % name
        text = ask
        while True:
            r = self._password_form(_("Password"), text)
            if r is None:
                raise crypt.CryptError("cancel", _("Not opened: %s") % name)
            if self.panes:
                self._busy(_("Checking the password..."))
            plain = formats.unlock(data, r["password"]) if r["password"] else None
            self.msg = None
            if plain is not None:
                return plain, None
            text = _("Wrong password. Check the keyboard layout and Caps Lock.") + "\n" + ask

    def cmd_open(self):
        path = self.ui.file_dialog(_("Open file"), self._folder())
        if path:
            self.office.open(path, self)

    def cmd_recent(self):
        path = self.office.choose_recent(self)
        if path:
            self.office.open(path, self)

    def open_path(self, path):
        """Open a file of this program. Return the document or None."""
        path = os.path.abspath(os.path.expanduser(path))
        for d in self.docs:
            if d.path and os.path.abspath(d.path) == path:
                self.show_doc(d)
                return d
        d = self.DOC()
        if not os.path.exists(path):
            d.path = path
            self._add(d)
            self.message(_("New file: %s") % d.name)
            return d
        self._busy(_("Opening %s...") % os.path.basename(path))
        if not self._read(d, path):
            return None
        self._add(d)
        self.state.touch(path)
        self.message(_("Opened: %s") % d.name)
        self.opened(d)
        return d

    def opened(self, d):
        """A document was opened from a file."""

    def _read(self, d, path, locks=()):
        self.msg = None
        try:
            d.open(path, lambda data: self._unlock(data, os.path.basename(path), locks))
        except crypt.CryptError as e:
            self._tell(path, e)
            return False
        except (OSError, FormatError, MemoryError) as e:
            self.ui.message(_("Error"), _("Cannot open file:\n%s\n%s") % (
                path, getattr(e, "strerror", None) or e or type(e).__name__), error=True)
            return False
        return True

    def cmd_save(self):
        self.save_doc()

    def cmd_save_as(self):
        self.save_as()

    def save_as(self, doc=None):
        doc = doc or self.doc
        ext = ext_of(doc.path) if doc.path else ""
        if ext not in dict(self.SAVE):
            ext = self.SAVE[0][0]
        name = os.path.splitext(doc.name)[0] + ext if doc.path else doc.title or ""
        title = _("Save as") + " (%s)" % ", ".join(e for e, _n in self.SAVE)
        path = self.ask_path(title, name, self.SAVE, doc.path)
        if not path:
            return self._not_saved(doc)
        return self.save_doc(doc, path)

    def ask_path(self, title, name, formats, own=None):
        """Ask for a file to write. The extension says which format; without one, the first."""
        folder = self._folder()
        known = [e for e, _n in formats]
        while True:
            path = self._new_file(title, folder, name, own)
            if not path:
                return None
            folder, name = os.path.split(path)
            if ext_of(path) in known:
                return path
            if not os.path.splitext(path)[1]:
                path += known[0]
                if not os.path.exists(path) or path == own or self.ui.confirm(
                        title, _("File \"%s\" already exists.\nReplace it?") % os.path.basename(path),
                        ((_("&Yes"), True), (_("&No, another name"), False)), default=1, cancel=False):
                    return path
                continue
            self.ui.message(title, _("The name should end with one of these:\n%s") %
                            "\n".join("%s  %s" % f for f in formats), error=True)

    def save_doc(self, doc=None, path=None, unprotect=False):
        doc = doc or self.doc
        if path is None and doc.path is None:
            return self.save_as(doc)
        target = path or doc.path
        ext = ext_of(target)
        if ext not in dict(self.SAVE):
            self.ui.message(_("Save"), _("Files of this type can only be opened, not saved.\n"
                                         "Choose another name."))
            return self.save_as(doc)
        own = target == doc.path

        def refuse(title, text):
            return not self.ui.confirm(title, text, default=1, cancel=False)

        if own and self._changed_on_disk(doc) and refuse(
                _("File changed"), _("\"%s\" was changed by another program.\n"
                                     "Save anyway and replace those changes?") % doc.name):
            return self._not_saved(doc)
        if own and doc.readonly and os.path.exists(target) and not os.access(target, os.W_OK) and refuse(
                _("Write-protected file"), _("\"%s\" is write-protected.\nSave anyway?") % doc.name):
            return self._not_saved(doc)
        if own and doc.lossy and doc.lossy not in doc.allowed and refuse(
                _("Save"), _("\"%s\" has parts that Dornix Office does not know:\n%s\n"
                             "They will be lost. Save anyway?") % (doc.name, doc.lossy)):
            return self._not_saved(doc)
        doc.allowed.add(doc.lossy)
        lost = doc.losses(ext)
        if lost and (ext, lost) not in doc.allowed:
            if not self.ui.confirm(_("Save"), lost + "\n" + _("Continue?"), cancel=False):
                return self._not_saved(doc)
            doc.allowed.add((ext, lost))
        if doc.lock is None and not unprotect and crypt.is_encrypted_file(target) and refuse(
                _("Encrypted file"), _("\"%s\" is encrypted on the disk.\nReplace it with text that anyone can read?")
                % os.path.basename(target)):
            return self._not_saved(doc)
        self._busy(_("Saving..."))
        try:
            data = doc.dump(ext)
            if doc.lock is not None:
                data = doc.lock.seal(data)
            problem = self._backup(doc, target)
            self._store(doc, target, data)
        except (crypt.CryptError, FormatError) as e:
            self.msg = None
            self.ui.message(_("Write error"), _("The file was not saved.") + "\n" + str(e), error=True)
            return self._not_saved(doc)
        except OSError as e:
            text = _("Cannot save file:\n%s\n%s\n\nSave under another name?")
            if isinstance(e, DamagedFile):
                doc.saved_id = -1
            if self.ui.confirm(_("Write error"), text % (target, e.strerror or e), cancel=False):
                return self.save_as(doc)
            return self._not_saved(doc)
        self._drop_copy(doc)
        self.state.touch(target)
        self.saved(doc)
        if problem:
            self.message(_("Saved, but without a backup copy: %s") % problem, error=True)
        else:
            self.message((_("Saved: %s") if doc.lock is None else _("Saved with a password: %s")) % doc.name)
        return True

    def saved(self, doc):
        """A document was written."""

    def _backup(self, doc, target):
        """The copy "file~", if the person wants copies. Return what went wrong."""
        real = os.path.realpath(target)
        if not self.cfg["backup"] or not os.path.isfile(real) or doc.disk_lock is not doc.lock:
            return None
        try:
            with open(real, "rb") as src:
                write_private(real + "~", src.read(), os.fstat(src.fileno()).st_mode & 0o777)
        except OSError as e:
            return e.strerror or str(e)

    def _store(self, doc, target, data):
        store(target, data, lambda: self._write_copy(doc))
        doc.path = target
        doc.disk_lock = doc.lock
        doc.readonly = False
        doc.lossy = False
        doc.saved_id = doc.state_id
        doc.stamp = stamp(os.path.realpath(target))

    def _unsaved(self, doc):
        return doc.modified

    def _may_close(self, doc, title):
        if not self._unsaved(doc):
            return True
        self.show_doc(doc)
        r = self.ui.confirm(title, _("Save changes to \"%s\"?") % doc.name,
                            ((_("&Yes"), "yes"), (_("&No"), "no"), (_("&Cancel"), None)), cancel=None)
        return r == "no" or r == "yes" and self.save_doc(doc)

    def cmd_close(self):
        d = self.doc
        if d is None or not self._may_close(d, _("Close")):
            return
        self._drop_copy(d)
        self.docs.remove(d)
        self.active = min(self.active, len(self.docs) - 1)
        if not self.docs:
            self.closed = True
            self.leave(None)

    # ---------------------------------------------------------------- export
    def export(self, title, formats, make):
        """make(extension) returns the bytes of the new file."""
        if not self._may_leave(title):
            return
        old, name = self._called()
        if old:
            name = os.path.splitext(os.path.basename(old))[0] + formats[0][0]
        if old and name == os.path.basename(old):
            name = os.path.splitext(name)[0] + "-export" + formats[0][0]
        path = self.ask_path(title, name, formats)
        if not path:
            self.message(_("Nothing was written"), error=True)
            return
        try:
            self._busy(_("Saving..."))
            self._write_over(path, make(ext_of(path)))
        except OSError as e:
            self.ui.message(_("Error"), e.strerror or str(e), error=True)
            return
        except FormatError as e:
            self.ui.message(title, str(e), error=True)
            return
        self.message(_("Exported: %s") % path)

    def _called(self):
        """(path, title of a document without one)"""
        return self.doc.path, self.doc.title or ""

    def print_text(self, text):
        from ded import export
        printers = export.printers()
        printer = None
        if len(printers) > 1:
            i = self.ui.choose(_("Printer"), printers)
            if i is None:
                return
            printer = printers[i]
        n = self._ask_int(_("Print"), _("Print %s. Copies:") % ("\"%s\"" % self.doc.name if self.doc else ""),
                          1, 1, 999)
        if not n:
            return
        try:
            export.print_text(text, printer, n)
        except RuntimeError as e:
            self.ui.message(_("Print"), _("No print system found (lp/lpr). Export to PDF or DOCX instead.")
                            if str(e) == "noprint" else str(e), error=True)
            return
        self.message(_("Sent to printer"))

    def cmd_print(self):
        self.print_text(self.as_text())

    def as_text(self):
        """The document as plain text, for printing and for the text editor."""
        return ""

    # ================================================================ recovery and outside changes
    def on_idle(self):
        self._check_external()
        self.autosave()
        self.office.tick(self)

    def autosave(self, typing=False):
        """See ded: after a pause soon, while typing seldom, for big documents even less often."""
        start = time.monotonic()
        if not self.cfg["autosave"] or \
                start - self.last_autosave < max(15 if typing else 5, 30 * self._copy_time):
            return
        self.save_copies()
        self.last_autosave = time.monotonic()
        self._copy_time = self.last_autosave - start

    def save_copies(self):
        for d in self.docs:
            try:
                if d.modified:
                    self._write_copy(d)
            except Exception as e:
                self.message(_("No recovery copy: %s") % (getattr(e, "strerror", None) or e), error=True)

    def _write_copy(self, d):
        version = (d.path, d.edits, d.lock is None)
        if d.copy is not None and d.copied == version:
            return
        data = d.dump(d.EXT)
        if d.lock is not None:
            data = d.lock.seal_copy(data)
        about = {"path": d.path and os.path.abspath(d.path), "time": time.time(), "app": self.NAME,
                 "title": d.title}
        d.copy = self.copies.write(d.copy, d.path, data, d.lock is not None, about)
        d.copied = version

    def _drop_copy(self, d):
        if d.copy is not None:
            self.copies.drop(d.copy)
        d.copy = d.copied = None

    def restore(self, copy):
        """Open a recovery copy as a changed document."""
        about = copy.about()
        with open(copy.file(), "rb") as f:
            data = f.read()
        d = self.DOC()
        lock = None
        if crypt.is_encrypted(data):
            data, lock = self._unlock(data, os.path.basename(about.get("path") or _("Untitled")))
        d.load(data, d.EXT)
        d.forget_history()
        path = about.get("path")
        if isinstance(path, str):
            d.path = path
            d.stamp = stamp(path)
        d.title = about.get("title") if isinstance(about.get("title"), str) else None
        d.lock = lock
        d.saved_id = -1
        d.copy = copy
        self._add(d)
        self.message(_("Restored unsaved changes"))

    def _check_external(self):
        d = self.doc
        if d is None or not d.path or d.stamp is None:
            return
        now = stamp(d.path)
        if now is None or now == d.stamp:
            return
        before, d.stamp = d.stamp, now
        if d.modified:
            self.draw()
            if not self.ui.confirm(_("File changed"),
                                   _("\"%s\" was changed by another program.\n"
                                     "Reload it and lose your changes?") % d.name,
                                   ((_("&Reload"), True), (_("&Keep mine"), False)), default=1,
                                   cancel=False, sudden=True):
                self.message(_("Your text is kept, F2 writes it"))
                return
        new = self.DOC()
        if self._read(new, d.path, [d.lock]):
            self._drop_copy(d)
            self.docs[self.active] = new
            self.reloaded(d, new)
            self.message(_("Reloaded \"%s\": changed on disk") % new.name)
        else:
            d.stamp = before

    def reloaded(self, old, new):
        """The file was read again: keep the place on the screen."""


def office_menu():
    return [(_("&Home screen"), "M-q", "home"), (_("&Next program"), "C-F6", "next_app"),
            (_("&Calculator..."), "M-=", "calc"), None, (_("E&xit Dornix Office"), "", "exit_office")]


def draw_menubar(app, W, name):
    """ded's menu bar with the name of the program at the right."""
    p, ui = app.pal, app.ui
    ui.fill(0, 0, W, p["menu"])
    titles = [parse_hot(t)[0] for t, _x in app.menus]
    total = sum(display_width(t) for t in titles)
    clock = time.strftime("%H:%M")
    pad = 2 if total + 2 * len(titles) + 1 <= W - len(clock) - 2 else 1
    show_clock = total + pad * len(titles) + 1 <= W - len(clock) - 2
    x = 0 if pad == 1 else 1
    app.menu_x = []
    for (title, _x), text in zip(app.menus, titles):
        w = display_width(text) + pad
        if x + w > W:
            break
        ui.put_hot(0, x + pad // 2 + (pad == 1), title, p["menu"], p["menu_hot"])
        app.menu_x.append((x, x + w))
        x += w
    if show_clock:
        ui.put(0, W - len(clock) - 1, clock, p["menu"])
        if W - x <= len(clock) + display_width(name) + 4:
            name = getattr(app, "SHORT_TITLE", name)
        n = display_width(name)
        if W - x > len(clock) + n + 4:
            ui.put(0, W - len(clock) - n - 3, name, p["menu_dis"])


def readable(e):
    """An OSError as a text for people."""
    return e.strerror if isinstance(e, OSError) and e.strerror else str(e)


__all__ = ["OfficeApp", "FileDoc", "FormatError", "ext_of", "DED_BIND", "errno", "readable"]
