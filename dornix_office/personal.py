"""The person's own calendar and address book: one file each, written after every change."""

import os

from ded import crypt
from ded.buffer import stamp, store
from ded.i18n import _

from . import settings
from .base import OfficeApp, readable


class PersonalApp(OfficeApp):
    """A program with a document that is always there. Other files of the same kind can be opened
    beside it; they are saved as usual."""

    KEY = ""            # name of the setting with another place for the file
    FILE = ""           # its name in the folder with data
    TITLE_OWN = ""      # how the document is called

    def file(self):
        return settings.data_file(self.office.opt, self.KEY, self.FILE)

    def is_own(self, d):
        return bool(d and d.path) and os.path.abspath(d.path) == os.path.abspath(self.file())

    def begin(self):
        """Show the personal document."""
        for d in self.docs:
            if self.is_own(d):
                return self.show_doc(d)
        path = self.file()
        d = self.DOC()
        if os.path.exists(path):
            if not self._read(d, path):
                if not self.docs:
                    self.docs.append(self.DOC())    # an empty one; the damaged file stays as it is
                return
        d.path = path
        d.title = _(self.TITLE_OWN)
        self.docs.insert(0, d)
        self.active = 0

    def loop(self):
        if not self.docs:
            self.begin()
        super().loop()

    def _dispatch(self, k):
        super()._dispatch(k)
        self.keep()

    def keep(self):
        """Write the personal document if it has changed."""
        for d in self.docs:
            if not self.is_own(d) or not d.modified:
                continue
            now = stamp(d.path)
            if now is not None and now != d.stamp:      # changed by a synchronisation: ask as usual
                self._check_external()
                if not d.modified or d not in self.docs:
                    continue
            try:
                os.makedirs(os.path.dirname(d.path), mode=0o700, exist_ok=True)
                data = d.dump(d.EXT)
                if d.lock is not None:
                    data = d.lock.seal(data)
                self._store(d, d.path, data)
                self._drop_copy(d)
            except (OSError, crypt.CryptError) as e:
                self.message(_("Cannot save file:\n%s\n%s").replace("\n", " ") % (d.path, readable(e)), error=True)

    def reloaded(self, old, new):
        new.title = old.title

    def status_left(self):
        return _(self.TITLE_OWN) if self.is_own(self.doc) else super().status_left()

    def cmd_close(self):
        super().cmd_close()

    def cmd_place(self):
        """Another folder for the file: one that is synchronised between computers."""
        path = self.ui.file_dialog(_("Where to keep: %s") % _(self.TITLE_OWN), os.path.dirname(self.file()) if
                                   os.path.isdir(os.path.dirname(self.file())) else None,
                                   self.FILE, must_exist=False)
        if not path:
            return
        if not path.lower().endswith(self.DOC.EXT):
            path += self.DOC.EXT
        self.keep()
        if not os.path.exists(path):
            own = next((d for d in self.docs if self.is_own(d)), None)
            try:
                store(path, own.dump(own.EXT) if own is not None and own.lock is None else b"")
            except OSError as e:
                return self.ui.message(_("Error"), readable(e), error=True)
        self.docs = [d for d in self.docs if not self.is_own(d)]
        self.office.set_option(self.KEY, path)
        self.begin()
        self.message(_("Kept in: %s") % path)


def peek(office, name, key, file, cls, cache={}):
    """The personal document for reading, also when its program is not open. None: there is none
    or it is protected by a password."""
    app = office.apps.get(name)
    if app is not None:
        for d in app.docs:
            if app.is_own(d):
                return d
    path = settings.data_file(office.opt, key, file)
    now = stamp(path)
    if now is None:
        return None
    if cache.get(name, (None,))[0] != (path, now):
        d = cls()
        try:
            with open(path, "rb") as f:
                data = f.read()
            if crypt.is_encrypted(data):
                d = None
            else:
                d.load(data, cls.EXT)
        except Exception:
            d = None
        cache[name] = (path, now), d
    return cache[name][1]
