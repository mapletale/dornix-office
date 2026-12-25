"""Calendar: month, week, day, list of what is ahead, tasks."""

import datetime
import re
import time

from ded.i18n import N_, _, get_language
from ded.textutil import display_width
from ded.ui import _wrap, clip

from .agenda import DAY, DAYS, Agenda, Item, day_of, parse_rule, show_when
from .dates import fmt_date, fmt_time, parse_date, parse_time
from .history import GONE
from .personal import PersonalApp, peek
from .sheet import framed
from .widgets import CLICK, add_months, month_name, pad, weekday_names

VIEWS = ("month", "week", "day", "list", "tasks")
ALARMS = (None, 0, 5, 10, 15, 30, 60, 120, 1440, 2880, 10080)


def day_name(d):
    return _("Monday Tuesday Wednesday Thursday Friday Saturday Sunday").split()[d.weekday()]


def month_of(d):
    """25 декабря, December 25."""
    names = _("january|february|march|april|may|june|july|august|september|october|november|december (after a day)"
              ).partition(" (")[0].split("|")
    name = names[d.month - 1]
    return "%s %d" % (month_name(d.month), d.day) if get_language() == "en" else "%d %s" % (d.day, name)


def long_date(t):
    d = datetime.date(*t[:3]) if isinstance(t, time.struct_time) else t
    return "%s, %s" % (day_name(d), month_of(d)) if get_language() == "en" else "%s, %s" % (day_name(d).lower(), month_of(d))


def alarm_name(a):
    if a is None:
        return _("no")
    if a == 0:
        return _("at the time of the event")
    if a % 1440 == 0:
        return _("days before: %d") % (a // 1440)
    if a % 60 == 0:
        return _("hours before: %d") % (a // 60)
    return _("minutes before: %d") % a


def when_text(start, item):
    """The time of an event on one of its days."""
    if item.all_day:
        return ""
    return fmt_time(start)


def quick(text, day):
    """"14:30-15:30 Dentist" -> an event on this day; no time - for the whole day."""
    m = re.match(r"\s*(\d{1,2}[:.]\d{2})\s*(?:[-–—]\s*(\d{1,2}[:.]\d{2}))?\s+(.+)$", text)
    t1 = parse_time(m.group(1)) if m else None
    if t1 is None:
        return Item(title=text.strip(), start=day, end=day + DAY)
    start = datetime.datetime.combine(day, t1)
    t2 = parse_time(m.group(2)) if m.group(2) else None
    end = datetime.datetime.combine(day, t2) if t2 else start + datetime.timedelta(hours=1)
    if end < start:
        end += DAY
    return Item(title=m.group(3).strip(), start=start, end=end)


# ================================================================ for the home screen and reminders
def own(office):
    return peek(office, "calendar", "calendar", "calendar.ics", Agenda)


def birthdays(office):
    from . import contacts
    return contacts.birthdays(office)


def today(office, now):
    """[(text, color)]: what is on today."""
    day = datetime.date(*now[:3])
    doc = own(office)
    out = []
    try:
        found = (doc or Agenda()).between(day, day + DAY, birthdays(office)).get(day, [])
        for start, _n, it in found:
            past = not it.all_day and start + it.length < datetime.datetime(*now[:5])
            text = it.title if it.all_day or day_of(start) != day else fmt_time(start) + "  " + it.title
            out.append((text + (" (%s)" % it.place if it.place else ""),
                        "magenta" if it.birthday else "gray" if past else None))
        for _n, it in doc.tasks() if doc else ():
            if not it.done and it.start is not None and day_of(it.start) <= day:
                out.append(("[ ] " + it.title, "red" if day_of(it.start) < day else "yellow"))
    except Exception:       # a strange calendar must not close the home screen
        return [(_("The calendar cannot be read"), "red")]
    return out or [(_("Nothing is planned. F7 - calendar"), "gray")]


def due(office):
    """[(key, text)]: reminders whose time has come in the last minutes."""
    doc = own(office)
    if doc is None:
        return []
    now = datetime.datetime.now()
    out = []
    ahead = max([it.alarm for it in doc.items.values() if it.alarm is not None] or [0])
    lo = now.date() - DAY
    hi = (now + datetime.timedelta(minutes=max(0, ahead))).date() + 2 * DAY
    rows = [(s, it) for d, v in doc.between(lo, hi).items() for s, _n, it in v if day_of(s) == d]
    rows += [(it.start, it) for _n, it in doc.tasks() if not it.done and it.start is not None]
    for start, it in rows:
        if it.alarm is None:
            continue
        at = start if isinstance(start, datetime.datetime) else datetime.datetime.combine(start, datetime.time(9))
        t = at - datetime.timedelta(minutes=it.alarm)
        if t <= now < max(t + datetime.timedelta(minutes=15), at):
            text = "%s\n%s%s" % (it.title, fmt_date(at), "" if it.all_day else " " + fmt_time(at))
            out.append(((it.uid, show_when(start)), text + ("\n" + it.place if it.place else "")))
    return out


class Calendar(PersonalApp):
    NAME = "calendar"
    TITLE = N_("Calendar")
    TITLE_OWN = N_("My calendar")
    KEY, FILE = "calendar", "calendar.ics"
    DOC = Agenda
    OPEN = (".ics", ".ical", ".ifb")
    SAVE = ((".ics", "iCalendar"),)
    FKEYS = [("1", N_("Help"), "help"), ("2", N_("Save"), "save"), ("3", N_("Open"), "open"),
             ("4", N_("Edit"), "edit"), ("5", N_("Today"), "today"), ("6", N_("Task"), "new_task"),
             ("7", N_("Search"), "find"), ("8", N_("Delete"), "delete"), ("9", N_("Event"), "new_event"),
             ("10", N_("Menu"), "menu")]
    KEYS = {"F4": "edit", "F5": "today", "F6": "new_task", "F8": "delete", "F9": "new_event", "Ins": "new_event",
            "C-n": "new_event", "Del": "delete", "C-d": "duplicate", "C-g": "goto", "C-F6": "next_app"}
    MENU_ALT = ["f", "e", "s", "v", "w", "h"]

    def __init__(self, office):
        super().__init__(office)
        self.day = datetime.date.today()
        self.view = "month"
        self.sel = 0                # chosen record of the day or of the list
        self.inside = False         # month and week: the arrows walk over the records of the day
        self.top = 0
        self.zones = []
        self.query = ""

    # ================================================================ menus
    def all_menus(self):
        return [
            (_("&File"), [
                (_("&Open another calendar..."), "F3", "open"), (_("&Import into my calendar..."), "", "import"),
                (_("Save &as..."), "S-F2", "save_as"), (_("Encr&ypt with password..."), "", "password"),
                (_("&Where my calendar is kept..."), "", "place"), None,
                (_("&Export the list to CSV, HTML..."), "", "export"), (_("&Print..."), "C-p", "print"), None,
                (_("&Close window"), "C-w", "close"), (_("E&xit"), "M-x", "quit")]),
            (_("&Edit"), [
                (_("New &event..."), "F9", "new_event"), (_("New &task..."), "F6", "new_task"), None,
                (_("E&dit..."), "F4", "edit"), (_("Dupl&icate"), "C-d", "duplicate"),
                (_("De&lete"), "F8", "delete"), (_("Task is do&ne"), "", "done"), None,
                (_("&Undo"), "C-z", "undo"), (_("&Redo"), "C-y", "redo"), None,
                (_("&Copy as text"), "C-c", "copy"), (_("Delete tasks that are done"), "", "clean")]),
            (_("&Search"), [
                (_("&Find..."), "F7", "find"), (_("&Today"), "F5", "today"), (_("&Go to date..."), "C-g", "goto")]),
            (_("&View"), [
                (_("Mo&nth"), "", "month"), (_("&Week"), "", "week"), (_("&Day"), "", "day"),
                (_("What is a&head"), "", "list"), (_("Tas&ks"), "", "tasks"), None] + self.view_items()),
            self.window_menu(),
            self.help_menu(),
        ]

    def checked(self):
        return dict({v: self.view == v for v in VIEWS})

    # ================================================================ data
    def records(self, day):
        """[(start, number, item)] of a day; tasks with this date come last."""
        found = list(self._between(day, day + DAY).get(day, []))
        for n, it in self.doc.items.items():
            if it.task and it.start is not None and day_of(it.start) == day:
                found.append((it.start, n, it))
        return found

    def _between(self, lo, hi):
        more = birthdays(self.office) if self.is_own(self.doc) else ()
        return self.doc.between(lo, hi, more)

    def _month_items(self, lo, hi):
        found = {d: list(v) for d, v in self._between(lo, hi).items()}
        for n, it in self.doc.items.items():
            if it.task and it.start is not None and lo <= day_of(it.start) < hi:
                found.setdefault(day_of(it.start), []).append((it.start, n, it))
        return found

    def rows(self):
        """Records that the selection walks over in this view."""
        if self.view == "list":
            out = []
            for d, v in sorted(self._month_items(self.day, self.day + 366 * DAY).items()):
                out += [(d,) + e[1:] + (e[0],) for e in v if day_of(e[0]) == d or d == self.day]
            return out[:500]
        if self.view == "tasks":
            return [(it.start, n, it, it.start) for n, it in self.doc.tasks()]
        return [(self.day, n, it, s) for s, n, it in self.records(self.day)]

    def current(self):
        """(number, item, its start) or None"""
        rows = self.rows()
        if not rows or self.view in ("month", "week") and not self.inside:
            return None
        self.sel = max(0, min(self.sel, len(rows) - 1))
        _d, n, it, start = rows[self.sel]
        return n, it, start

    def color(self, it, day):
        if it.birthday:
            return "magenta"
        if it.done:
            return "gray"
        if it.task:
            return "red" if it.start is not None and day_of(it.start) < datetime.date.today() else "yellow"
        if it.category:
            return ("green", "cyan", "blue", "magenta", "yellow")[sum(map(ord, it.category.lower())) % 5]
        return "cyan" if it.all_day else None

    def line(self, it, start, day):
        if it.task:
            return ("[x] " if it.done else "[ ] ") + it.title
        t = "" if it.all_day or day_of(start) != day else fmt_time(start) + " "
        return t + it.title

    # ================================================================ drawing
    def draw_body(self, y, h, W):
        for i in range(h):
            self.ui.fill(y + i, 0, W, self.pal["text"])
        self.zones = []
        self._tabs(y, W)
        getattr(self, "_draw_" + self.view)(y + 1, h - 1, W)
        return None

    def _tabs(self, y, W):
        p, ui = self.pal, self.ui
        ui.fill(y, 0, W, p["tabs"])
        x = 1
        names = {"month": _("Month"), "week": _("Week"), "day": _("Day"), "list": _("Ahead"), "tasks": _("Tasks")}
        for i, v in enumerate(VIEWS):
            text = " %d %s " % (i + 1, names[v])
            self.zones.append((y, x, x + display_width(text), "view", v))
            x += ui.put(y, x, text, p["tab_active"] if v == self.view else p["tabs"]) + 1
        if self.view in ("month", "list"):
            title = "%s %d" % (month_name(self.day.month), self.day.year)
        elif self.view == "week":
            a = self._week()[0]
            title = _("Week %d") % a.isocalendar()[1] + ", " + "%s – %s" % (fmt_date(a), fmt_date(a + 6 * DAY))
        elif self.view == "day":
            title = "%s, %s" % (day_name(self.day), fmt_date(self.day))
        else:
            title = _("Left to do: %d") % sum(not it.done for _n, it in self.doc.tasks())
        w = display_width(title)
        if x + w + 2 < W:
            ui.put(y, W - w - 2, title, p["tab_mod"])

    @property
    def first(self):
        return self.office.opt["first_weekday"]

    def _week(self):
        a = self.day - DAY * ((self.day.weekday() - self.first) % 7)
        return [a + DAY * i for i in range(7)]

    def _day_attr(self, d, base="text"):
        p = self.pal
        if d == datetime.date.today():
            return p["status_acc"]
        if d.weekday() >= 5:
            return p.mix("red", None, base)
        return p["syn_tag"]

    def _draw_month(self, y, h, W):
        p, ui = self.pal, self.ui
        side = min(44, W // 3) if W >= 100 else 0
        gw = W - side
        a = self.day.replace(day=1)
        a -= DAY * ((a.weekday() - self.first) % 7)
        n = 6 if (a + 35 * DAY).month == self.day.month else 5
        panel = 0 if side else max(4, min(7, h - 1 - n * 2 - 1))
        ch = max(1, (h - 1 - panel) // n)
        cw = gw // 7
        names = weekday_names()
        ui.fill(y, 0, gw, p["text"])
        for i in range(7):
            wd = (self.first + i) % 7
            ui.put(y, i * cw + 1, day_name(a + i * DAY) if cw > 12 else names[wd],
                   p.mix("red", None, "text") if wd >= 5 else p["syn_tag"], cw - 1)
        found = self._month_items(a, a + 7 * n * DAY)
        for i in range(n * 7):
            d = a + i * DAY
            cy, cx = y + 1 + i // 7 * ch, i % 7 * cw
            on = d == self.day
            base = "curline" if on else "text"
            for k in range(ch):
                ui.fill(cy + k, cx, cw - 1, p[base])
                ui.put(cy + k, cx + cw - 1, "│", p["eof"])
            self.zones += [(cy + k, cx, cx + cw, "date", d) for k in range(ch)]
            items = found.get(d, [])
            at = p["list_sel"] if on and not self.inside else self._day_attr(d, base) if d.month == self.day.month \
                or d == datetime.date.today() else p.mix("gray", None, base)
            ui.put(cy, cx + 1, "%2d" % d.day, at)
            if ch < 3:          # no room for names: how many there are
                room = cw - 5
                x = cx + 4
                for start, _n, it in items[:max(0, room)]:
                    text = "●" if ch == 1 or room < 8 else "●"
                    ui.put(cy, x, text, p.mix(self.color(it, d) or "white", None, base))
                    x += 1
                if ch == 2 and items:
                    ui.put(cy + 1, cx + 1, clip(self.line(items[0][2], items[0][0], d), cw - 2)[0],
                           p.mix(self.color(items[0][2], d), None, base))
                continue
            for k in range(ch - 1):
                if k >= len(items):
                    break
                start, _n, it = items[k]
                text = self.line(it, start, d)
                if k == ch - 2 and len(items) > ch - 1:
                    text = "+%d" % (len(items) - k)
                ui.put(cy + 1 + k, cx + 1, clip(text, cw - 2)[0], p.mix(self.color(it, d), None, base))
        if side:
            self._draw_panel(y, gw, h, side)
        else:
            top = y + 1 + n * ch
            self._draw_panel(top, 0, y + h - top, W)

    def _draw_panel(self, y, x, h, w):
        """The records of the chosen day."""
        p, ui = self.pal, self.ui
        title = "%s, %s" % (day_name(self.day), month_of(self.day))
        ui.frame(y, x, h, w, title, attr=p["text"], border_attr=p["linenum_cur"] if self.inside else p["eof"],
                 title_attr=p["linenum_cur"], shadow=False)
        rows = self.records(self.day)
        if not rows:
            self.inside = False
            ui.put(y + 1, x + 2, _("Free. Just type: 14:30 Dentist"), p["special"], w - 4)
            return
        self.sel = max(0, min(self.sel, len(rows) - 1))
        n = h - 2
        top = max(0, min(self.sel - n + 1, len(rows) - n)) if self.inside else 0
        for i in range(n):
            if top + i >= len(rows):
                break
            start, _n, it = rows[top + i]
            on = self.inside and top + i == self.sel
            a = p["list_sel"] if on else p.mix(self.color(it, self.day), None, "text")
            text = self.line(it, start, self.day) + (" (%s)" % it.place if it.place else "")
            if not on and i == n - 1 and top + n < len(rows):
                text = _("and %d more...") % (len(rows) - top - i)
            if on:
                ui.fill(y + 1 + i, x + 1, w - 2, a)
            ui.put(y + 1 + i, x + 2, clip(text, w - 4)[0], a)
            self.zones.append((y + 1 + i, x + 1, x + w - 1, "row", top + i))

    def _draw_week(self, y, h, W):
        p, ui = self.pal, self.ui
        days = self._week()
        found = self._month_items(days[0], days[-1] + DAY)
        cw = W // 7
        for i, d in enumerate(days):
            x = i * cw
            w = cw - 1 if i < 6 else W - x
            on = d == self.day
            base = "curline" if on else "text"
            for k in range(h):
                ui.fill(y + k, x, w, p[base])
                if i < 6:
                    ui.put(y + k, x + w, "│", p["eof"])
            self.zones += [(y + k, x, x + cw, "date", d) for k in range(h)]
            head = "%s %d" % (day_name(d) if cw > 14 else weekday_names()[d.weekday()], d.day)
            ui.put(y, x + 1, head, p["list_sel"] if on and not self.inside else self._day_attr(d, base), w - 1)
            yy = y + 2
            if on:
                self.sel = max(0, min(self.sel, len(found.get(d, [])) - 1))
                self.inside = self.inside and bool(found.get(d))
            for k, (start, _n, it) in enumerate(found.get(d, [])):
                here = on and self.inside and k == self.sel
                a = p["list_sel"] if here else p.mix(self.color(it, d), None, base)
                text = self.line(it, start, d)
                lines = _wrap(text, max(4, w - 2)) or [""]
                if yy + 1 > y + h:
                    ui.put(y + h - 1, x + 1, "…", p["special"])
                    break
                for line in lines[:4 if w > 12 else 3]:
                    if yy < y + h:
                        ui.fill(yy, x, w, a) if here else None
                        ui.put(yy, x + 1, line, a, w - 1)
                        self.zones.append((yy, x, x + w, "of_day", (d, k)))
                        yy += 1
                yy += 1 if h > 14 else 0

    def _draw_day(self, y, h, W):
        """Hours down the screen; what lasts for whole days is above them."""
        p, ui = self.pal, self.ui
        rows = self.records(self.day)
        self.sel = max(0, min(self.sel, len(rows) - 1))
        yy = y
        timed = []
        for i, (start, _n, it) in enumerate(rows):
            if not it.all_day and not it.task and day_of(start) == self.day:
                timed.append((i, start, it))
                continue
            a = p["list_sel"] if i == self.sel else p.mix(self.color(it, self.day), None, "text")
            if yy < y + h // 2:
                ui.fill(yy, 0, W, a)
                ui.put(yy, 8, self.line(it, start, self.day), a, W - 9)
                self.zones.append((yy, 0, W, "row", i))
                yy += 1
        room = y + h - yy
        hours = [s.hour for _i, s, _it in timed]
        lo = min(hours + [8])
        chosen = next((s.hour for i, s, _it in timed if i == self.sel), lo)
        lines = []          # (text, record or None)
        now = datetime.datetime.now()
        for hour in range(0, 24):
            here = [t for t in timed if t[1].hour == hour]
            if not here:
                lines.append((hour, None, None, None))
            for k, (i, s, it) in enumerate(here):
                lines.append((hour if k == 0 else None, i, s, it))
        start_at = next(k for k, ln in enumerate(lines) if ln[0] == lo)
        want = next((k for k, ln in enumerate(lines) if ln[1] == self.sel), 0) if chosen else 0
        top = max(0, min(max(start_at, want - room + 1), len(lines) - room))
        busy = []
        for _i, s, it in timed:
            busy.append((s, s + it.length, it))
        for k in range(room):
            if top + k >= len(lines):
                break
            hour, i, s, it = lines[top + k]
            if hour is not None:
                cur = self.day == now.date() and hour == now.hour
                ui.put(yy + k, 1, "%02d:00" % hour, p["linenum_cur"] if cur else p["linenum"])
            ui.put(yy + k, 7, "│", p["eof"])
            if it is None:
                t = datetime.datetime.combine(self.day, datetime.time(hour))
                going = next((b for b in busy if b[0] < t < b[1]), None)
                if going:
                    ui.put(yy + k, 8, "┆", p.mix(self.color(going[2], self.day) or "white", None, "text"))
                continue
            a = p["list_sel"] if i == self.sel else p.mix(self.color(it, self.day), None, "text")
            end = s + it.length
            text = " %s–%s  %s" % (fmt_time(s), fmt_time(end), it.title) if end > s else " %s  %s" % (fmt_time(s), it.title)
            if it.place:
                text += "  (%s)" % it.place
            if i == self.sel:
                ui.fill(yy + k, 8, W - 8, a)
            ui.put(yy + k, 8, text, a, W - 9)
            self.zones.append((yy + k, 0, W, "row", i))

    def _draw_list(self, y, h, W):
        rows = self.rows()
        lines = []
        last = None
        for i, (d, _n, it, start) in enumerate(rows):
            if d != last:
                if last is not None:
                    lines.append(None)
                lines.append(d)
                last = d
            lines.append((i, self.line(it, start, d) + ("  (%s)" % it.place if it.place else ""), it, d))
        self._draw_lines(lines, rows, y, h, W, _("Nothing is planned for a year ahead. F9 - a new event."))

    def _draw_tasks(self, y, h, W):
        rows = self.rows()
        lines = []
        today_ = datetime.date.today()
        last = None
        for i, (_d, _n, it, start) in enumerate(rows):
            d = day_of(start) if start else None
            head = _("Done") if it.done else _("No date") if d is None else _("Overdue") if d < today_ else \
                _("Today") if d == today_ else _("Later")
            if head != last:
                if last is not None:
                    lines.append(None)
                lines.append(head)
                last = head
            text = ("[x] " if it.done else "[ ] ") + ("! " if 0 < it.priority < 5 else "") + it.title
            if d is not None and d != today_:
                text += "  · " + fmt_date(d)
            lines.append((i, text, it, d or today_))
        self._draw_lines(lines, rows, y, h, W, _("No tasks. F6 - a new one, Space - done."))

    def _draw_lines(self, lines, rows, y, h, W, empty):
        p, ui = self.pal, self.ui
        if not rows:
            ui.put(y + 1, 3, empty, p["special"], W - 4)
            return
        self.sel = max(0, min(self.sel, len(rows) - 1))
        at = next(k for k, ln in enumerate(lines) if isinstance(ln, tuple) and ln[0] == self.sel)
        self.top = max(at - h + 1, min(self.top, max(0, at - 1)))
        self.top = max(0, min(self.top, len(lines) - h))
        for k in range(h):
            if self.top + k >= len(lines):
                break
            ln = lines[self.top + k]
            if ln is None:
                continue
            if not isinstance(ln, tuple):
                text = ln if isinstance(ln, str) else "%s, %s" % (day_name(ln), fmt_date(ln))
                ui.put(y + k, 2, text, self._day_attr(ln) if not isinstance(ln, str) else p["syn_tag"])
                continue
            i, text, it, d = ln
            a = p["list_sel"] if i == self.sel else p.mix(self.color(it, d), None, "text")
            if i == self.sel:
                ui.fill(y + k, 0, W, a)
            ui.put(y + k, 5, clip(text, W - 6)[0], a)
            self.zones.append((y + k, 0, W, "row", i))
        ui._scrollbar(y, W - 1, h, self.top, len(lines)) if len(lines) > h else None

    def status_parts(self):
        out = []
        found = self.current()
        if found:
            _n, it, _s = found
            if it.rule:
                out.append((" ↻ ", "status"))
            if it.alarm is not None:
                out.append((" ♪ ", "status"))
        out.append((" %s " % fmt_date(self.day), "status_hi"))
        return out

    # ================================================================ keys
    def on_key(self, k):
        if isinstance(k, tuple):
            self._quick(k[1].strip().replace("\n", " "))
            return True
        walk = self.view in ("day", "list", "tasks") or self.inside
        if k in ("Left", "Right", "Up", "Down") and not (walk and k in ("Up", "Down")):
            if self.view == "tasks":
                return True
            self.inside = False
            self._go(self.day + DAY * {"Left": -1, "Right": 1, "Up": -7, "Down": 7}[k])
        elif k in ("Up", "Down"):
            n = len(self.rows())
            if self.inside and k == "Up" and self.sel == 0:
                self.inside = False
            else:
                self.sel = max(0, min(self.sel + (1 if k == "Down" else -1), n - 1))
        elif k in ("PgUp", "PgDn"):
            s = 1 if k == "PgDn" else -1
            if self.view == "tasks":
                self.sel = max(0, min(self.sel + 10 * s, len(self.rows()) - 1))
            elif self.view in ("month", "list"):
                self._go(add_months(self.day, s))
            else:
                self._go(self.day + DAY * s * (7 if self.view == "week" else 1))
        elif k == "Home":
            self.execute("today")
        elif k == "End" and self.view in ("list", "tasks", "day"):
            self.sel = len(self.rows()) - 1
        elif k == "Tab" and self.view in ("month", "week"):
            self.inside = not self.inside and bool(self.records(self.day))
            self.sel = 0
        elif k == "Esc":
            self.inside = False
        elif k == "Enter":
            if walk and self.rows():
                self.cmd_edit()
            elif self.records(self.day) and self.view in ("month", "week"):
                self.inside, self.sel = True, 0
            else:
                self.cmd_new_event()
        elif k == " " and self.current():
            self.cmd_done()
        elif isinstance(k, str) and len(k) == 1 and k in "12345" and not self.inside:
            r = self._ask_or_view(k)
            if r is not None:
                self._quick(r)
        elif isinstance(k, str) and len(k) == 1 and k.isprintable() and k != " ":
            self._quick(None, k)
        else:
            return False
        return True

    def _ask_or_view(self, k):
        """1-5 switch the view; "14:30 Dentist" begins with a digit too, so look at the next key."""
        nxt = self.keys.read(350)
        if nxt is not None and isinstance(nxt, str) and len(nxt) == 1 and (nxt.isdigit() or nxt in ":."):
            self._quick(None, k + nxt)
            return None
        self.execute(VIEWS[int(k) - 1])
        if nxt is not None:
            self._dispatch(nxt)
        return None

    def _go(self, day):
        self.day = day
        self.sel = 0

    def _quick(self, text, typed=""):
        """One line is enough: "14:30-15:30 Dentist"."""
        if text is None:
            text = self._line_prompt(typed)
        if not text or not text.strip():
            return
        if self.view == "tasks":
            it = Item(task=True, title=text.strip())
        else:
            it = quick(text, self.day)
        self._add_item(it)

    def _line_prompt(self, typed):
        title = _("New task") if self.view == "tasks" else month_of(self.day)
        f = {"type": "edit", "name": "text", "label": _("&Task:") if self.view == "tasks" else _("&Time and text:"),
             "value": typed}
        r = self.ui.form(title, [dict(f, fresh=False)], check=lambda v: None)
        return r and r["text"]

    def _add_item(self, it):
        with self.doc.edit():
            n = self.doc.add(it)
        self._select(n)
        self.message(_("Added: %s") % it.title)

    def _select(self, n):
        self.inside = self.view in ("month", "week")
        for i, r in enumerate(self.rows()):
            if r[1] == n:
                self.sel = i
                return
        self.inside = False

    def on_click(self, y, x, bs):
        if not bs & CLICK:
            return
        for yy, x1, x2, what, v in reversed(self.zones):
            if yy != y or not x1 <= x < x2:
                continue
            if what == "view":
                self.execute(v)
            elif what == "date":
                again = v == self.day and not self.inside
                self.inside = False
                self._go(v)
                if again and not self.records(v):
                    self.cmd_new_event()
            elif what == "of_day":
                self._go(v[0])
                self._hit(v[1], self.inside)
            else:
                self._hit(v, True)
            return

    def _hit(self, i, open_again):
        same = self.sel == i and open_again and (self.inside or self.view in ("day", "list", "tasks"))
        self.sel = i
        self.inside = self.view in ("month", "week")
        if same:
            self.draw()
            self.cmd_edit()

    def on_wheel(self, step, y, x):
        if self.view in ("month", "week"):
            self.on_key("PgDn" if step > 0 else "PgUp")
        else:
            self.on_key("Down" if step > 0 else "Up")

    # ================================================================ commands
    def _set_view(self, v):
        self.view, self.inside, self.sel, self.top = v, False, 0, 0

    cmd_month = lambda self: self._set_view("month")
    cmd_week = lambda self: self._set_view("week")
    cmd_day = lambda self: self._set_view("day")
    cmd_list = lambda self: self._set_view("list")
    cmd_tasks = lambda self: self._set_view("tasks")

    def cmd_today(self):
        self.inside = False
        self._go(datetime.date.today())

    def cmd_goto(self):
        d = self.ui.pick_date(self.day, self.first)
        if d:
            self._go(d)

    def cmd_new(self):
        self.cmd_new_event()

    def cmd_new_event(self):
        it = self._event_form(_("New event"), Item(title="", start=self.day, end=self.day + DAY))
        if it:
            self._go(day_of(it.start))
            self._add_item(it)

    def cmd_new_task(self):
        it = self._task_form(_("New task"), Item(task=True, start=self.day if self.view in ("month", "week", "day") else None))
        if it:
            self._add_item(it)

    def _categories(self):
        return sorted({it.category for it in self.doc.items.values() if it.category}, key=str.lower)

    def _event_form(self, title, it):
        rules = [("", _("no")), ("FREQ=DAILY", _("every day")),
                 ("FREQ=WEEKLY;BYDAY=MO,TU,WE,TH,FR", _("on working days")),
                 ("FREQ=WEEKLY", _("every week")), ("FREQ=WEEKLY;INTERVAL=2", _("every two weeks")),
                 ("FREQ=MONTHLY", _("every month")), ("FREQ=YEARLY", _("every year"))]
        rule = parse_rule(it.rule) if it.rule else {}
        until = rule.pop("UNTIL", "")
        plain = ";".join("%s=%s" % kv for kv in rule.items())
        if rule.get("FREQ") == "WEEKLY" and rule.get("BYDAY") == DAYS[it.start.weekday()]:
            plain = plain.replace(";BYDAY=" + rule["BYDAY"], "")
        if plain and plain not in dict(rules):
            rules.append((plain, _("as in the file: %s") % plain))
        from .agenda import parse_when
        end_day = (it.end - DAY if it.all_day else it.end.date()) if it.end else day_of(it.start)
        alarms = ALARMS if it.alarm in ALARMS else ALARMS + (it.alarm,)
        fields = [
            {"type": "edit", "name": "title", "label": _("&What:"), "value": it.title},
            {"type": "date", "name": "day", "label": _("&Date:"), "value": day_of(it.start), "need": True},
            {"type": "edit", "name": "t1", "label": _("&Begins at (empty - all day):"),
             "value": "" if it.all_day else fmt_time(it.start)},
            {"type": "edit", "name": "t2", "label": _("&Ends at:"),
             "value": "" if it.all_day or not it.end else fmt_time(it.end)},
            {"type": "date", "name": "last", "label": _("&Last day:"),
             "value": end_day if end_day != day_of(it.start) else None},
            {"type": "choice", "name": "rule", "label": _("&Repeat:"), "value": plain, "items": rules},
            {"type": "date", "name": "until", "label": _("Repeat &until:"),
             "value": day_of(parse_when(until)) if until and parse_when(until) else None},
            {"type": "choice", "name": "alarm", "label": _("Re&mind:"), "value": it.alarm,
             "items": [(a, alarm_name(a)) for a in alarms]},
            {"type": "edit", "name": "place", "label": _("&Place:"), "value": it.place},
            {"type": "edit", "name": "category", "label": _("&Category:"), "value": it.category,
             "history": self._categories()},
            {"type": "text", "name": "notes", "label": _("&Notes:"), "value": it.notes, "rows": 4},
        ]

        def check(v):
            if not v["title"].strip():
                return _("What is it about?")
            for name in ("t1", "t2"):
                if v[name].strip() and parse_time(v[name]) is None:
                    return _("This is not a time: %s") % v[name]
            if v["last"] and v["last"] < v["day"]:
                return _("The last day is before the first one")
            return None

        v = self.ui.form(title, fields, 70, check=check)
        if v is None:
            return None
        t1, t2 = parse_time(v["t1"]), parse_time(v["t2"])
        last = v["last"] or v["day"]
        if t1 is None:
            start, end = v["day"], last + DAY
        else:
            start = datetime.datetime.combine(v["day"], t1)
            end = datetime.datetime.combine(last, t2) if t2 else \
                start + (it.length if not it.all_day and not v["t2"].strip() and last == v["day"] and it.end is None
                         else datetime.timedelta(hours=1))
            if end < start:
                end += DAY
        rule = v["rule"]
        if rule and v["until"]:
            rule += ";UNTIL=" + show_when(v["until"])
        return it.copy(title=v["title"].strip(), start=start, end=end, rule=rule, alarm=v["alarm"],
                       place=v["place"].strip(), category=v["category"].strip(), notes=v["notes"].rstrip())

    def _task_form(self, title, it):
        alarms = ALARMS if it.alarm in ALARMS else ALARMS + (it.alarm,)
        v = self.ui.form(title, [
            {"type": "edit", "name": "title", "label": _("&What:"), "value": it.title},
            {"type": "date", "name": "day", "label": _("&Date:"), "value": day_of(it.start) if it.start else None},
            {"type": "choice", "name": "priority", "label": _("&Importance:"),
             "value": 1 if 0 < it.priority < 5 else 9 if it.priority > 5 else 0,
             "items": [(0, _("usual")), (1, _("high")), (9, _("low"))]},
            {"type": "choice", "name": "alarm", "label": _("Re&mind:"), "value": it.alarm,
             "items": [(a, alarm_name(a)) for a in alarms]},
            {"type": "edit", "name": "category", "label": _("&Category:"), "value": it.category,
             "history": self._categories()},
            {"type": "check", "name": "done", "label": _("D&one"), "value": it.done},
            {"type": "text", "name": "notes", "label": _("&Notes:"), "value": it.notes, "rows": 4},
        ], 66, check=lambda v: None if v["title"].strip() else _("What is it about?"))
        if v is None:
            return None
        start = v["day"]
        if start and it.start is not None and not it.all_day and start == day_of(it.start):
            start = it.start            # a task from another program may have a time
        return it.copy(title=v["title"].strip(), start=start, priority=v["priority"], alarm=v["alarm"],
                       category=v["category"].strip(), notes=v["notes"].rstrip(), done=v["done"],
                       finished=(it.finished or datetime.datetime.now()) if v["done"] else None)

    def _which(self, title, it, start):
        """A repeated event: which of them? "one", "all", "next" or None."""
        if not it.rule:
            return "all"
        return self.ui.confirm(title, _("\"%s\" is repeated. Which ones?") % it.title,
                               ((_("&Only this one"), "one"), (_("This and &later"), "next"), (_("&All"), "all"),
                                (_("&Cancel"), None)), cancel=None)

    def _own_or_birthday(self, it):
        if it.birthday:
            self.message(_("Birthdays come from the contacts, change them there"))
            return False
        return True

    def cmd_edit(self):
        found = self.current()
        if not found:
            if self.view in ("month", "week") and self.records(self.day):
                self.inside, self.sel = True, 0
                return
            return self.cmd_new_event()
        n, it, start = found
        if not self._own_or_birthday(it):
            return
        if it.task:
            new = self._task_form(_("Task"), it)
            if new:
                with self.doc.edit():
                    self.doc.put(self.doc.items, n, new)
                self._select(n)
            return
        which = self._which(_("Event"), it, start)
        if which is None:
            return
        if which == "all":
            new = self._event_form(_("Event"), it)
            if new is None:
                return
            with self.doc.edit():
                self.doc.put(self.doc.items, n, new)
            if not new.rule:
                self._go(day_of(new.start))
            return self._select(n)
        part = it.copy(start=start, end=start + it.length if it.end else None,
                       rule="" if which == "one" else it.rule, skip=(), dates=())
        new = self._event_form(_("Event"), part)
        if new is None:
            return
        with self.doc.edit():
            if which == "one":
                new = new.copy(instead=start, rule="")
            else:
                self._cut(n, it, start)
                new = new.copy(uid="")
            m = self.doc.add(new)
        self._go(day_of(new.start))
        self._select(m)

    def _cut(self, n, it, start):
        """End a series before this day."""
        if start == it.start:
            self.doc.put(self.doc.items, n, GONE)
            return
        rule = ";".join(p for p in it.rule.split(";") if not p.upper().startswith(("UNTIL=", "COUNT=")))
        self.doc.put(self.doc.items, n, it.copy(rule=rule + ";UNTIL=" + show_when(day_of(start) - DAY)))

    def cmd_delete(self):
        found = self.current()
        if not found:
            if self.view in ("month", "week") and self.records(self.day):
                self.inside, self.sel = True, 0
                self.message(_("Choose what to delete"))
            return
        n, it, start = found
        if not self._own_or_birthday(it):
            return
        which = self._which(_("Delete"), it, start) if not it.task else "all"
        if which is None:
            return
        with self.doc.edit():
            if which == "all":
                self.doc.put(self.doc.items, n, GONE)
                for m, other in list(self.doc.items.items()):
                    if other.uid == it.uid and other.instead is not None and it.instead is None:
                        self.doc.put(self.doc.items, m, GONE)
            elif which == "one":
                self.doc.put(self.doc.items, n, it.copy(skip=it.skip + (start,)))
            else:
                self._cut(n, it, start)
            if it.instead is not None:      # the day must not come back from the series
                for m, other in list(self.doc.items.items()):
                    if other.uid == it.uid and other.rule:
                        self.doc.put(self.doc.items, m, other.copy(skip=other.skip + (it.instead,)))
        self.message(_("Deleted: %s   Ctrl+Z - undo") % it.title)

    def cmd_duplicate(self):
        found = self.current()
        if found and self._own_or_birthday(found[1]):
            _n, it, start = found
            new = it.copy(uid="", rule="", skip=(), instead=None, dates=(), start=start,
                          end=start + it.length if it.end and start else it.end)
            new = self._task_form(_("New task"), new) if it.task else self._event_form(_("New event"), new)
            if new:
                if new.start:
                    self._go(day_of(new.start))
                self._add_item(new)

    def cmd_done(self):
        found = self.current()
        if not found:
            return
        n, it, _start = found
        if not it.task:
            return self.message(_("Only tasks can be done, events pass by themselves"))
        with self.doc.edit():
            self.doc.put(self.doc.items, n, it.copy(done=not it.done, finished=None if it.done else datetime.datetime.now()))
        if self.view != "tasks":
            self._select(n)

    def cmd_clean(self):
        old = [n for n, it in self.doc.items.items() if it.task and it.done]
        if not old:
            return self.message(_("No tasks are done yet"))
        if self.ui.confirm(_("Tasks"), _("Delete %d done task(s)?") % len(old), cancel=False):
            with self.doc.edit():
                for n in old:
                    self.doc.put(self.doc.items, n, GONE)

    def cmd_find(self):
        q = self.ui.prompt(_("Search"), _("&Find:"), self.query)
        if not q:
            return
        self.query = q
        low = q.lower()
        found = [(n, it) for n, it in self.doc.items.items()
                 if any(low in s.lower() for s in (it.title, it.place, it.notes, it.category))]
        if not found:
            return self.message(_("Not found: %s") % q, error=True)
        found.sort(key=lambda e: day_of(e[1].start) if e[1].start else datetime.date.max, reverse=True)
        i = self.ui.choose(_("Search"), ["%s  %s%s" % (pad(fmt_date(day_of(it.start)) if it.start else "", 10), it.title,
                                                       " (%s)" % it.place if it.place else "") for _n, it in found])
        if i is None:
            return
        n, it = found[i]
        if it.start is None or it.task:
            self._set_view("tasks")
        else:
            if self.view == "tasks":
                self._set_view("month")
            self._go(day_of(it.start))
        self._select(n)

    def cmd_copy(self):
        found = self.current()
        if found:
            _n, it, start = found
            text = "%s %s" % (fmt_date(day_of(start)), self.line(it, start, day_of(start))) if start else it.title
            text = "\n".join(t for t in (text, it.place, it.notes) if t)
        else:
            text = self.as_text()
        self.set_clip(text)
        self.message(_("Copied"))

    def cmd_import(self):
        path = self.ui.file_dialog(_("Import into my calendar"), None)
        if not path:
            return
        other = Agenda()
        if not self._read(other, path):
            return
        self.begin()
        mine = {(it.uid, it.instead) for it in self.doc.items.values()}
        new = [it for it in other.items.values() if (it.uid, it.instead) not in mine]
        if not new:
            return self.message(_("Everything from this file is in the calendar already"))
        with self.doc.edit():
            for it in new:
                self.doc.add(it)
        self.message(_("Added to the calendar: %d") % len(new))

    # ================================================================ text and export
    def table(self):
        rows = [[_("Date"), _("Time"), _("What"), _("Place"), _("Category"), _("Notes")]]
        view = self.view
        if view == "tasks":
            for _d, _n, it, start in self.rows():
                rows.append([fmt_date(day_of(start)) if start else "", _("done") if it.done else "", it.title, it.place,
                             it.category, it.notes])
            return rows
        lo, hi = self.day, self.day + DAY
        if view == "month":
            lo = self.day.replace(day=1)
            hi = add_months(lo, 1)
        elif view == "week":
            lo = self._week()[0]
            hi = lo + 7 * DAY
        elif view == "list":
            hi = lo + 366 * DAY
        for d, v in sorted(self._month_items(lo, hi).items()):
            for start, _n, it in v:
                t = "" if it.all_day or it.task else fmt_time(start) + ("–" + fmt_time(start + it.length) if it.length else "")
                rows.append([fmt_date(d), t, it.title, it.place, it.category, it.notes])
        return rows

    def as_text(self):
        rows = [r[:5] for r in self.table()]
        return "%s %d\n" % (month_name(self.day.month), self.day.year) + framed(rows)

    def cmd_export(self):
        import csv
        import io

        def make(ext):
            rows = self.table()
            if ext == ".csv":
                out = io.StringIO()
                csv.writer(out).writerows(rows)
                return ("\ufeff" + out.getvalue()).encode("utf-8")
            from .markup import html_table
            return html_table(_("Calendar"), rows).encode("utf-8")
        self.export(_("Export"), ((".csv", "CSV"), (".html", "HTML")), make)


__all__ = ["Calendar", "parse_date", "today", "due"]
