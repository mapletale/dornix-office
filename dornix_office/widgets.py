"""Dialogs that ded does not have: choices, dates and long texts in forms, a date picker."""

import calendar
import curses
import datetime

from ded import clipboard
from ded.i18n import _
from ded.keys import BUTTON5, read_mouse
from ded.textutil import display_width, word_left, word_right, wrap_points
from ded.ui import UI, LineEdit, _wrap, clip, hot_match, parse_hot

from .dates import fmt_date, parse_date

CLICK = curses.BUTTON1_PRESSED | curses.BUTTON1_CLICKED | curses.BUTTON1_DOUBLE_CLICKED


def pad(text, width, align="l"):
    """Cut or fill a text to exactly this many columns."""
    text, used = clip(text, width)
    room = width - used
    if align == "r":
        return " " * room + text
    if align == "c":
        return " " * (room // 2) + text + " " * (room - room // 2)
    return text + " " * room


class TextArea:
    """A small text editor inside a dialog or a program window."""

    MOVES = ("Left", "Right", "Up", "Down", "Home", "End", "PgUp", "PgDn", "C-Home", "C-End", "C-Left", "C-Right")

    def __init__(self, text=""):
        self.lines = text.split("\n")
        self.r = self.c = 0
        self.top = 0
        self.width = 40
        self.anchor = None          # the other end of the selection
        self._undo = []
        self._kind = None

    @property
    def text(self):
        return "\n".join(self.lines)

    def set(self, text):
        self.lines = text.split("\n")
        self.r = min(self.r, len(self.lines) - 1)
        self.c = min(self.c, len(self.lines[self.r]))
        self.anchor = None
        self._undo = []

    def end(self):
        self.r = len(self.lines) - 1
        self.c = len(self.lines[self.r])

    # ---------------------------------------------------------------- selection
    def selection(self):
        """((line, column), (line, column)) or None"""
        here = self.r, self.c
        if self.anchor is None or self.anchor == here:
            return None
        return min(self.anchor, here), max(self.anchor, here)

    def selected(self):
        s = self.selection()
        if not s:
            return ""
        (r1, c1), (r2, c2) = s
        if r1 == r2:
            return self.lines[r1][c1:c2]
        return "\n".join([self.lines[r1][c1:]] + self.lines[r1 + 1:r2] + [self.lines[r2][:c2]])

    def drop(self):
        """Delete the selected text. False if nothing is selected."""
        s = self.selection()
        self.anchor = None
        if not s:
            return False
        (r1, c1), (r2, c2) = s
        self.lines[r1:r2 + 1] = [self.lines[r1][:c1] + self.lines[r2][c2:]]
        self.r, self.c = r1, c1
        return True

    def _note(self, kind):
        if kind != self._kind or kind == "edit":
            self._undo.append((list(self.lines), self.r, self.c))
            del self._undo[:-200]
        self._kind = kind

    def insert(self, text):
        self.drop()
        line = self.lines[self.r]
        parts = text.split("\n")
        head, tail = line[:self.c], line[self.c:]
        if len(parts) == 1:
            self.lines[self.r] = head + text + tail
            self.c += len(text)
            return
        self.lines[self.r:self.r + 1] = [head + parts[0]] + parts[1:-1] + [parts[-1] + tail]
        self.r += len(parts) - 1
        self.c = len(parts[-1])

    def _rows(self):
        """Screen rows: (line, start, end)."""
        out = []
        for i, line in enumerate(self.lines):
            starts = wrap_points(line, max(1, self.width), 8)
            for k, s in enumerate(starts):
                out.append((i, s, starts[k + 1] if k + 1 < len(starts) else len(line)))
        return out

    def _row_of(self, rows):
        at = 0
        for i, (r, s, _e) in enumerate(rows):
            if r == self.r and s <= self.c:
                at = i
        return at

    def _vertical(self, step):
        rows = self._rows()
        i = self._row_of(rows)
        x = display_width(self.lines[self.r][rows[i][1]:self.c])
        j = max(0, min(i + step, len(rows) - 1))
        if i == j:
            return False
        r, s, e = rows[j]
        c = s
        while c < e and display_width(self.lines[r][s:c + 1]) <= x:
            c += 1
        if c == e and j + 1 < len(rows) and rows[j + 1][0] == r and c > s:
            c -= 1
        self.r, self.c = r, c
        return True

    def _move(self, k):
        line = self.lines[self.r]
        if k == "Left":
            if self.c:
                self.c -= 1
            elif self.r:
                self.r -= 1
                self.c = len(self.lines[self.r])
        elif k == "Right":
            if self.c < len(line):
                self.c += 1
            elif self.r + 1 < len(self.lines):
                self.r, self.c = self.r + 1, 0
        elif k in ("Up", "Down"):
            return self._vertical(-1 if k == "Up" else 1)
        elif k in ("PgUp", "PgDn"):
            self._vertical(-8 if k == "PgUp" else 8)
        elif k == "Home":
            self.c = 0
        elif k == "End":
            self.c = len(line)
        elif k == "C-Home":
            self.r = self.c = 0
        elif k == "C-End":
            self.end()
        elif k == "C-Left":
            self.c = word_left(line, self.c)
        elif k == "C-Right":
            self.c = word_right(line, self.c)
        return True

    def handle(self, k):
        """Return False if the key means nothing here."""
        line = self.lines[self.r]
        if isinstance(k, tuple):
            self._note("edit")
            self.insert(k[1])
            return True
        base = k.replace("S-", "", 1) if len(k) > 2 else k
        if base in self.MOVES:
            if base != k:
                self.anchor = self.anchor or (self.r, self.c)
                self._move(base)
                return True
            self.anchor = None
            return self._move(k)
        if k == "Enter":
            self._note("edit")
            self.insert("\n")
        elif k in ("Backspace", "Del") and self.selection():
            self._note("edit")
            self.drop()
        elif k == "Backspace":
            self._note("del")
            if self.c:
                self.lines[self.r] = line[:self.c - 1] + line[self.c:]
                self.c -= 1
            elif self.r:
                self.c = len(self.lines[self.r - 1])
                self.lines[self.r - 1:self.r + 1] = [self.lines[self.r - 1] + line]
                self.r -= 1
        elif k == "Del":
            self._note("del")
            if self.c < len(line):
                self.lines[self.r] = line[:self.c] + line[self.c + 1:]
            elif self.r + 1 < len(self.lines):
                self.lines[self.r:self.r + 2] = [line + self.lines[self.r + 1]]
        elif k in ("C-k", "F8"):
            self._note("edit")
            self.anchor = None
            del self.lines[self.r]
            if not self.lines:
                self.lines = [""]
            self.r = min(self.r, len(self.lines) - 1)
            self.c = 0
        elif k in ("M-Up", "M-Down"):
            j = self.r + (1 if k == "M-Down" else -1)
            if 0 <= j < len(self.lines):
                self._note("edit")
                self.lines[self.r], self.lines[j] = self.lines[j], line
                self.r = j
        elif k == "C-a":
            self.anchor = 0, 0
            self.end()
        elif k in ("C-c", "C-Ins", "C-x", "S-Del"):
            if self.selection():
                clipboard.copy(self.selected())
                TextArea.kept = self.selected()
                if k in ("C-x", "S-Del"):
                    self._note("edit")
                    self.drop()
        elif k == "C-z":
            if self._undo:
                self.lines, self.r, self.c = self._undo.pop()
                self._kind = self.anchor = None
        elif k in ("C-v", "S-Ins"):
            text = clipboard.paste() or self.kept
            if text:
                self._note("edit")
                self.insert(text)
        elif len(k) == 1:
            self._note("type")
            self.insert(k)
        else:
            return False
        return True

    kept = ""       # what was copied, if the system has no clipboard

    def click(self, row, col):
        rows = self._rows()
        i = min(self.top + row, len(rows) - 1)
        r, s, e = rows[i]
        c = s
        while c < e and display_width(self.lines[r][s:c + 1]) <= col:
            c += 1
        self.r, self.c, self.anchor = r, c, None

    def draw(self, ui, y, x, h, w, attr, focused, style=None):
        """Draw; return the place of the cursor. style(line number) gives another attribute."""
        self.width = w - 1
        rows = self._rows()
        i = self._row_of(rows)
        if i < self.top:
            self.top = i
        elif i >= self.top + h:
            self.top = i - h + 1
        self.top = max(0, min(self.top, len(rows) - 1))
        chosen = self.selection() if focused else None
        for n in range(h):
            a = attr
            if self.top + n >= len(rows):
                ui.fill(y + n, x, w, a)
                continue
            r, s, e = rows[self.top + n]
            if style:
                a = style(r) or attr
            ui.fill(y + n, x, w, a)
            ui.put(y + n, x, self.lines[r][s:e].replace("\t", "    "), a, w)
            if chosen and chosen[0][0] <= r <= chosen[1][0]:
                a1 = max(s, chosen[0][1]) if r == chosen[0][0] else s
                b1 = min(e, chosen[1][1]) if r == chosen[1][0] else e
                if a1 <= b1:
                    more = " " if r < chosen[1][0] and e == len(self.lines[r]) else ""
                    ui.put(y + n, x + display_width(self.lines[r][s:a1].replace("\t", "    ")),
                           self.lines[r][a1:b1].replace("\t", "    ") + more, ui.pal["sel"], w)
        if not focused:
            return None
        r, s, _e = rows[i]
        cx = display_width(self.lines[r][s:self.c].replace("\t", "    "))
        return y + i - self.top, x + min(cx, w - 1)


class OfficeUI(UI):
    """ded's dialogs and richer forms."""

    def form(self, title, fields, width=60, hint=None, text="", note=None, check=None, focus=0):
        """Fields of ded's form (edit, check) and:

        {"type": "choice", "items": [(value, label), ...]}   Left/Right, or Space for a list
        {"type": "date"}    an edit field, F4 opens a calendar; the value is a date or None
        {"type": "text", "rows": n}     several lines
        {"type": "label"}   only a text

        check(values) returns None or what is wrong; then the form stays open.
        """
        if check is None and all(f["type"] in ("edit", "check") for f in fields):
            return super().form(title, fields, width, hint, text, note)
        return _Form(self, title, fields, width, hint, text, note, check, focus).run()

    def pick_date(self, day=None, first=0):
        """A small calendar. Return a date or None."""
        day = day or datetime.date.today()
        while True:
            self.background()
            y, x, h, w = self.centered_box(12, 30)
            self.frame(y, x, h, w, "%s %d" % (month_name(day.month), day.year))
            draw_month(self, y + 1, x + 4, day.year, day.month, day, first)
            self.put(y + h - 2, x + 2, _("PgUp/PgDn - month"), self.pal["dialog_hot"], w - 4)
            self.refresh()
            k = self.read_key()
            step = {"Left": -1, "Right": 1, "Up": -7, "Down": 7}.get(k)
            try:
                if step:
                    day += datetime.timedelta(step)
                elif k in ("PgUp", "PgDn"):
                    day = add_months(day, 1 if k == "PgDn" else -1)
                elif k == "Home":
                    day = datetime.date.today()
                elif k == "Enter" or k == " ":
                    return day
                elif k in ("Esc", "F10"):
                    return None
                elif k == "Mouse":
                    pos = self.mouse(CLICK)
                    if pos:
                        hit = month_hit(pos[0] - y - 1, pos[1] - x - 4, day.year, day.month, first)
                        if hit:
                            return hit
            except OverflowError:
                pass

    def mouse(self, mask):
        """(y, x) if the last mouse event is one of these, else None."""
        try:
            _id, mx, my, _z, bs = read_mouse()
        except curses.error:
            return None
        return (my, mx) if bs & mask else None

    def columns(self, title, rows, heads, selected=0, hint=None):
        """Choose from a table; rows are tuples of texts."""
        widths = [max([display_width(h)] + [display_width(r[i]) for r in rows]) for i, h in enumerate(heads)]
        room = self.size()[1] - 12 - 2 * len(heads)
        while sum(widths) > room and max(widths) > 6:
            widths[widths.index(max(widths))] -= 1
        items = ["  ".join(pad(c, w) for c, w in zip(r, widths)) for r in rows]
        return self.choose(title, items, selected, filterable=True, hint=hint,
                           full=[" ".join(r) for r in rows])


def month_name(m, case="nom"):
    names = _("January February March April May June July August September October November December").split()
    return names[m - 1]


def weekday_names():
    return _("Mo Tu We Th Fr Sa Su").split()


def add_months(day, n):
    m = day.year * 12 + day.month - 1 + n
    y, m = divmod(m, 12)
    if not 1 <= y <= 9999:
        raise OverflowError
    return datetime.date(y, m + 1, min(day.day, calendar.monthrange(y, m + 1)[1]))


def draw_month(ui, y, x, year, month, day, first=0, marks=(), attr=None):
    """Seven rows, 21 columns."""
    pal = ui.pal
    base = pal["dialog"] if attr is None else attr
    names = weekday_names()
    ui.put(y, x, " ".join(pad(names[(first + i) % 7], 2) for i in range(7)), pal["dialog_title"])
    today = datetime.date.today()
    for r, week in enumerate(calendar.Calendar(first).monthdatescalendar(year, month)):
        for c, d in enumerate(week):
            if d.month != month:
                continue
            a = base
            if d == day:
                a = pal["list_sel"]
            elif d == today:
                a = pal["status_acc"]
            elif d in marks:
                a = pal["dialog_hot"]
            ui.put(y + 1 + r, x + c * 3, "%2d" % d.day, a)


def month_hit(row, col, year, month, first=0):
    weeks = calendar.Calendar(first).monthdatescalendar(year, month)
    if 1 <= row <= len(weeks) and 0 <= col < 21:
        d = weeks[row - 1][col // 3]
        return d if d.month == month else None
    return None


class _Form:
    def __init__(self, ui, title, fields, width, hint, text, note, check, focus):
        self.ui, self.title, self.fields, self.width = ui, title, fields, width
        self.hint, self.text, self.note, self.check = hint, text, note, check
        self.focus = focus
        self.top = 0
        self.wrong = None
        for f in fields:
            t = f["type"]
            if t == "edit":
                f["_w"] = LineEdit(str(f.get("value", "") or ""), f.get("history"))
                f["_w"].fresh = f.get("fresh", f["_w"].fresh)       # does typing replace the text?
            elif t == "date":
                v = f.get("value")
                f["_w"] = LineEdit(fmt_date(v) if v else "")
            elif t == "text":
                f["_w"] = TextArea(f.get("value") or "")
        while fields[self.focus]["type"] == "label":
            self.focus += 1

    def values(self):
        out = {}
        for f in self.fields:
            t = f["type"]
            if t in ("edit", "text"):
                out[f["name"]] = f["_w"].text
            elif t == "date":
                out[f["name"]] = parse_date(f["_w"].text)
            elif t != "label":
                out[f["name"]] = f["value"]
        return out

    def _bad_date(self):
        for i, f in enumerate(self.fields):
            if f["type"] == "date" and f["_w"].text.strip() and parse_date(f["_w"].text) is None:
                self.focus = i
                return _("This is not a date: %s") % f["_w"].text
            if f["type"] == "date" and f.get("need") and not f["_w"].text.strip():
                self.focus = i
                return _("A date is required")
        return None

    def _step(self, n):
        i = self.focus
        while True:
            i = (i + n) % len(self.fields)
            if self.fields[i]["type"] != "label":
                break
        self.focus = i

    def _draw(self):
        ui, pal = self.ui, self.ui.pal
        H, W = ui.size()
        fields = self.fields
        w = min(self.width, W - 2)
        about = [ln for p in self.text.split("\n") for ln in (_wrap(p, w - 6) or [""])] if self.text else []
        heights = [f.get("rows", 4) if f["type"] == "text" else 1 for f in fields]
        extra = 1 if self.note is not None or self.check is not None or any(f["type"] == "date" for f in fields) else 0
        room = H - 2 - 4 - extra - len(about)
        if room < 3 and about:
            about, room = [], H - 6 - extra
        for i, f in enumerate(fields):          # long texts give way first
            while f["type"] == "text" and sum(heights) > room and heights[i] > 2:
                heights[i] -= 1
        ui.background()
        body = max(1, min(sum(heights), room))
        y, x, h, w = ui.centered_box(body + len(about) + extra + 4, w)
        ui.frame(y, x, h, w, self.title)
        for i, ln in enumerate(about):
            ui.put(y + 1 + i, x + 3, ln, pal["dialog"], w - 6)
        yy = y + 1 + len(about)
        # scroll so that the field with the focus is seen in full
        before = sum(heights[:self.focus])
        if before < self.top:
            self.top = before
        if before + heights[self.focus] > self.top + body:
            self.top = before + heights[self.focus] - body
        self.top = max(0, min(self.top, sum(heights) - body))
        names = [parse_hot(f["label"])[0] for f in fields if f["type"] not in ("check", "label")]
        lw = min(max([display_width(n) for n in names] or [0]) + 2, (w - 6) // 2)
        self.zones = []
        cursor = None
        line = -self.top
        for i, f in enumerate(fields):
            for part in range(heights[i]):
                if 0 <= line < body:
                    c = self._draw_field(f, i, yy + line, x + 3, w - 6, lw, part, heights[i])
                    if i == self.focus and c:
                        cursor = c
                    self.zones.append((yy + line, i, part))
                line += 1
        if sum(heights) > body:
            ui._scrollbar(yy, x + w - 1, body, self.top, sum(heights))
        if extra:
            if self.wrong:
                ui.put(y + h - 3, x + 3, self.wrong, pal["error"], w - 6)
            elif self.note is not None:
                ui.put(y + h - 3, x + 3, self.note(self.values()), pal["dialog"], w - 6)
        t = fields[self.focus]["type"]
        hint = self.hint or {
            "choice": _("Left/Right, Space - choose   Enter - OK   Esc - cancel"),
            "date": _("F4 - calendar   Enter - OK   Esc - cancel"),
            "text": _("F2 - OK   Tab - next field   Esc - cancel"),
        }.get(t, _("Enter - OK   Esc - cancel   Tab - next field"))
        while len(hint) > w - 6 and "   " in hint:
            hint = hint.rsplit("   ", 1)[0]     # whole hints only
        ui.put(y + h - 2, x + 3, hint, pal["dialog_hot"], w - 6)
        self.box = (y, x, h, w, lw)
        ui.refresh(cursor)

    def _draw_field(self, f, i, y, x, w, lw, part, height):
        ui, pal = self.ui, self.ui.pal
        on = i == self.focus
        t = f["type"]
        if t == "label":
            ui.put(y, x, f["label"], pal["dialog_title"] if f.get("head") else pal["dialog"], w)
            return None
        if t == "check":
            a = pal["list_sel"] if on else pal["dialog"]
            ui.put(y, x, "[x] " if f["value"] else "[ ] ", a)
            ui.put_hot(y, x + 4, f["label"], a, a if on else pal["dialog_hot"], w - 4)
            return (y, x + 1) if on else None
        if part == 0:
            ui.put_hot(y, x, f["label"], pal["dialog"], pal["dialog_hot"], lw - 1)
        a = pal["input_focus"] if on else pal["input"]
        if t == "choice":
            label = dict(f["items"]).get(f["value"], str(f["value"]))
            ui.fill(y, x + lw, w - lw, a)
            ui.put(y, x + lw, "◄ " + pad(label, w - lw - 4) + " ►", a, w - lw)
            return (y, x + lw + 2) if on else None
        if t == "text":
            if part == 0:
                f["_cur"] = f["_w"].draw(ui, y, x + lw, height, w - lw, a, on)
            return f["_cur"]
        c = f["_w"].draw(ui, y, x + lw, w - lw, a, on)
        return c if on else None

    def run(self):
        ui = self.ui
        while True:
            self._draw()
            k = ui.read_key()
            self.wrong = None
            f = self.fields[self.focus]
            t = f["type"]
            if k == "Esc":
                return None
            if k in ("F2", "C-s") or k == "Enter" and t != "text":
                self.wrong = self._bad_date()
                if self.wrong is None:
                    values = self.values()
                    self.wrong = self.check(values) if self.check else None
                    if self.wrong is None:
                        return values
                continue
            if k == "Mouse":
                self._click()
            elif k == "Tab":
                self._step(1)
            elif k == "S-Tab":
                self._step(-1)
            elif t == "text":
                if f["_w"].handle(k) is False and k in ("Up", "Down"):
                    self._step(-1 if k == "Up" else 1)
            elif k in ("Up", "Down"):
                self._step(-1 if k == "Up" else 1)
            elif isinstance(k, str) and k.startswith("M-") and len(k) == 3:
                for i, ff in enumerate(self.fields):
                    text, hi = parse_hot(ff["label"])
                    if hi >= 0 and hot_match(k[2], text[hi]):
                        self.focus = i
                        if ff["type"] == "check":
                            ff["value"] = not ff["value"]
                        break
            elif t == "check":
                if k == " ":
                    f["value"] = not f["value"]
            elif t == "choice":
                self._choose(f, k)
            elif t == "date" and k == "F4":
                d = ui.pick_date(parse_date(f["_w"].text))
                if d:
                    f["_w"].set(fmt_date(d))
            else:
                f["_w"].handle(k)

    def _choose(self, f, k):
        values = [v for v, _l in f["items"]]
        i = values.index(f["value"]) if f["value"] in values else 0
        if k in ("Left", "Right"):
            i = (i + (1 if k == "Right" else -1)) % len(values)
        elif k in (" ", "F4"):
            j = self.ui.choose(parse_hot(f["label"])[0].rstrip(":"), [lb for _v, lb in f["items"]], i)
            i = i if j is None else j
        elif isinstance(k, str) and len(k) == 1:
            for step in range(1, len(values) + 1):
                j = (i + step) % len(values)
                if f["items"][j][1] and hot_match(k, f["items"][j][1][0]):
                    i = j
                    break
        f["value"] = values[i]

    def _click(self):
        try:
            _id, mx, my, _z, bs = read_mouse()
        except curses.error:
            return
        if bs & curses.BUTTON4_PRESSED or bs & BUTTON5:
            self._step(-1 if bs & curses.BUTTON4_PRESSED else 1)
            return
        if not bs & CLICK:
            return
        _y, x, _h, w, lw = self.box
        for yy, i, part in self.zones:
            f = self.fields[i]
            if yy != my or not x < mx < x + w - 1 or f["type"] == "label":
                continue
            self.focus = i
            if f["type"] == "check":
                f["value"] = not f["value"]
            elif f["type"] == "text":
                f["_w"].click(part, mx - x - 3 - lw)
            elif f["type"] == "choice" and mx >= x + 3 + lw:
                self._choose(f, "Left" if mx < x + 5 + lw else "Right" if mx >= x + w - 5 else " ")
