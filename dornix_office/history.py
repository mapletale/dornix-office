"""Undo and redo for any document made of dictionaries and attributes.

A program changes its document only through put() and assign(). Values are never changed in
place: a list or a tuple is replaced by a new one. So the old value is enough to go back.
"""

import time
from contextlib import contextmanager

GONE = object()         # "there was no such key"
LIMIT = 1000


class Group:
    __slots__ = ("id", "kind", "ops", "before", "after", "time")

    def __init__(self, gid, kind, before):
        self.id = gid
        self.kind = kind
        self.ops = []
        self.before = before
        self.after = before
        self.time = time.monotonic()


class History:
    def __init__(self):
        self.undo_stack = []
        self.redo_stack = []
        self.edits = 0          # grows with every change, also with undo
        self.saved_id = 0
        self._oldest_id = 0
        self._next_id = 1
        self._cur = None
        self._depth = 0

    # what a program can add
    def place(self):
        """Where the user is; go(place) returns there after undo."""
        return None

    def go(self, place):
        pass

    def changed(self):
        """Called after every change."""

    @property
    def state_id(self):
        return self.undo_stack[-1].id if self.undo_stack else self._oldest_id

    @property
    def modified(self):
        return self.state_id != self.saved_id

    def forget_history(self):
        self.undo_stack.clear()
        self.redo_stack.clear()
        self.saved_id = self._oldest_id = 0
        self._cur = None

    @contextmanager
    def edit(self, kind="edit"):
        """Everything changed inside is one step for undo. If it fails, nothing is changed.
        Steps of a kind that begins with "type" follow each other as one if there is no pause."""
        outer = self._depth == 0
        if outer:
            self._cur = Group(self._next_id, kind, self.place())
        self._depth += 1
        try:
            yield
        except BaseException:
            if outer:
                self._revert(self._cur.ops)
                self._cur.ops = []
            raise
        finally:
            self._depth -= 1
            if outer:
                g, self._cur = self._cur, None
                last = self.undo_stack[-1] if self.undo_stack else None
                if g.ops and last and kind.startswith("type") and last.kind == kind and not self.redo_stack and \
                        self.saved_id != last.id and time.monotonic() - last.time < 2:
                    last.ops += g.ops
                    last.after, last.time = self.place(), time.monotonic()
                elif g.ops:
                    g.after = self.place()
                    self._next_id += 1
                    self.undo_stack.append(g)
                    self.redo_stack.clear()
                    if len(self.undo_stack) > LIMIT:
                        self._oldest_id = self.undo_stack.pop(0).id
                self.edits += 1
                self.changed()

    def put(self, d, key, value):
        """d[key] = value; value GONE deletes the key."""
        old = d.get(key, GONE)
        if old is value or (old is not GONE and value is not GONE and type(old) is type(value) and old == value):
            return
        self._cur.ops.append((d, key, old, value))
        _set(d, key, value)

    def assign(self, obj, name, value):
        old = getattr(obj, name)
        if old is value:
            return
        self._cur.ops.append((obj, name, old, value))
        _set(obj, name, value)

    @staticmethod
    def _revert(ops):
        for obj, key, old, _new in reversed(ops):
            _set(obj, key, old)

    def undo(self):
        if not self.undo_stack:
            return False
        g = self.undo_stack.pop()
        self._revert(g.ops)
        self.redo_stack.append(g)
        self._after(g.before)
        return True

    def redo(self):
        if not self.redo_stack:
            return False
        g = self.redo_stack.pop()
        for obj, key, _old, new in g.ops:
            _set(obj, key, new)
        self.undo_stack.append(g)
        self._after(g.after)
        return True

    def _after(self, place):
        self.edits += 1
        self.changed()
        self.go(place)


def _set(obj, key, value):
    if not isinstance(obj, dict):
        setattr(obj, key, value)
    elif value is GONE:
        obj.pop(key, None)
    else:
        obj[key] = value
