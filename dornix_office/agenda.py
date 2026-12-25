"""Events and tasks: reading and writing iCalendar files, repetition."""

import calendar
import datetime
import re
import secrets

from .base import FileDoc, FormatError
from .vobject import Line, components, decode, escape, fold, split, unescape, unfold, write

DAYS = ("MO", "TU", "WE", "TH", "FR", "SA", "SU")
DAY = datetime.timedelta(1)
_KNOWN = {"UID", "SUMMARY", "DTSTART", "DTEND", "DURATION", "DUE", "LOCATION", "DESCRIPTION", "CATEGORIES",
          "RRULE", "EXDATE", "RECURRENCE-ID", "STATUS", "COMPLETED", "PERCENT-COMPLETE", "PRIORITY", "DTSTAMP",
          "LAST-MODIFIED"}


class Item:
    """An event or a task. Never changed in place: see copy()."""

    FIELDS = {"uid": "", "task": False, "title": "", "start": None, "end": None, "place": "", "notes": "",
              "category": "", "rule": "", "skip": (), "instead": None, "alarm": None, "done": False,
              "finished": None, "priority": 0, "extra": (), "dates": (), "birthday": False}
    __slots__ = tuple(FIELDS)

    def __init__(self, **kw):
        for k, v in self.FIELDS.items():
            setattr(self, k, kw.get(k, v))
        if not self.uid:
            self.uid = secrets.token_hex(12) + "@dornix"

    def copy(self, **kw):
        return Item(**dict({k: getattr(self, k) for k in self.FIELDS}, **kw))

    @property
    def all_day(self):
        return not isinstance(self.start, datetime.datetime)

    @property
    def length(self):
        """Days for an event of whole days, time for another one."""
        if self.start is None or self.end is None:
            return DAY if self.all_day else datetime.timedelta(0)
        return max(self.end - self.start, DAY if self.all_day else datetime.timedelta(0))


def day_of(when):
    return when.date() if isinstance(when, datetime.datetime) else when


# ================================================================ repetition
def parse_rule(text):
    out = {}
    for part in text.upper().split(";"):
        k, _eq, v = part.partition("=")
        out[k.strip()] = v.strip()
    return out


def _numbers(rule, key):
    return [int(v) for v in rule.get(key, "").split(",") if re.fullmatch(r"[+-]?\d+", v)]


def _month_days(y, m, rule, start):
    """Days of the month that the rule names, or the day it started on."""
    last = calendar.monthrange(y, m)[1]
    days = _numbers(rule, "BYMONTHDAY")
    by = rule.get("BYDAY")
    if days:
        found = {d if d > 0 else last + 1 + d for d in days}
        found = [datetime.date(y, m, d) for d in sorted(found) if 1 <= d <= last]
        return [d for d in found if not by or DAYS[d.weekday()] in by.split(",")]
    if by:
        return _weekdays([datetime.date(y, m, d) for d in range(1, last + 1)], by)
    return [datetime.date(y, m, start.day)] if start.day <= last else []


def _weekdays(dates, by):
    out = set()
    for part in by.split(","):
        m = re.fullmatch(r"([+-]?\d+)?(MO|TU|WE|TH|FR|SA|SU)", part.strip())
        if not m:
            continue
        found = [d for d in dates if DAYS[d.weekday()] == m.group(2)]
        if m.group(1):
            n = int(m.group(1))
            found = found[n - 1:n] if n > 0 else found[n:len(found) + n + 1] if -n <= len(found) else []
        out.update(found)
    return sorted(out)


def _periods(start, rule):
    """Lists of dates, one list for a day, week, month or year of the rule."""
    freq = rule.get("FREQ")
    step = max(1, (_numbers(rule, "INTERVAL") or [1])[0])
    months = _numbers(rule, "BYMONTH")
    if freq == "DAILY":
        d = start
        days = _numbers(rule, "BYMONTHDAY")
        by = rule.get("BYDAY", "").split(",")
        while True:
            ok = (not months or d.month in months) and (not days or d.day in days) and \
                (by == [""] or DAYS[d.weekday()] in by)
            yield d, [d] if ok else []
            d += DAY * step
    elif freq == "WEEKLY":
        first = DAYS.index(rule.get("WKST", "MO")) if rule.get("WKST", "MO") in DAYS else 0
        week = start - DAY * ((start.weekday() - first) % 7)
        by = [d for d in rule.get("BYDAY", "").split(",") if d in DAYS] or [DAYS[start.weekday()]]
        while True:
            dates = [week + DAY * i for i in range(7)]
            yield week, [d for d in dates if DAYS[d.weekday()] in by and (not months or d.month in months)]
            week += DAY * 7 * step
    elif freq == "MONTHLY":
        n = start.year * 12 + start.month - 1
        while True:
            y, m = divmod(n, 12)
            m += 1
            yield datetime.date(y, m, 1), _month_days(y, m, rule, start) if not months or m in months else []
            n += step
    elif freq == "YEARLY":
        y = start.year
        while True:
            by = rule.get("BYDAY")
            if by and not months and not rule.get("BYMONTHDAY"):
                dates = _weekdays([datetime.date(y, 1, 1) + DAY * i for i in range(365 + calendar.isleap(y))], by)
            else:
                dates = [d for m in sorted(months or [start.month]) for d in _month_days(y, m, rule, start)]
            yield datetime.date(y, 1, 1), dates
            y += step


def occurrences(item, lo, hi):
    """Starts of the event that touch the days from lo up to hi (not including it)."""
    start = item.start
    if start is None:
        return []
    span = item.length
    days = span if item.all_day else day_of(max(item.start, item.start + span - datetime.timedelta(0, 1))) - \
        day_of(item.start) + DAY
    first = day_of(start)
    if not item.rule:
        return [start] if first < hi and first + days > lo else []
    rule = parse_rule(item.rule)
    count = (_numbers(rule, "COUNT") or [None])[0]
    until = _until(rule.get("UNTIL", ""), item.all_day)
    skip = set(item.skip)
    places = _numbers(rule, "BYSETPOS")
    out, n = [], 0
    try:
        for i, (at, dates) in enumerate(_periods(first, rule)):
            if at >= hi or i > 60000:
                break
            if places:
                dates = [dates[p - 1 if p > 0 else p] for p in places if p and abs(p) <= len(dates)]
            for d in sorted(dates):
                if d < first:
                    continue
                when = d if item.all_day else datetime.datetime.combine(d, start.time())
                if until is not None and when > until:
                    return out
                n += 1
                if d < hi and d + days > lo and when not in skip:
                    out.append(when)
                if count is not None and n >= count:
                    return out
    except (OverflowError, ValueError):     # the year 10000
        pass
    if not n and i == 0 and first < hi and first + days > lo:       # a rule we do not know
        return [start]
    return out


def _until(text, all_day):
    when = parse_when(text) if text else None
    if when is None:
        return None
    if all_day:
        return day_of(when)
    return when if isinstance(when, datetime.datetime) else datetime.datetime.combine(when, datetime.time(23, 59, 59))


# ================================================================ values
_WHEN = re.compile(r"(\d{4})(\d\d)(\d\d)(?:T(\d\d)(\d\d)(\d\d)?(Z)?)?$")


def parse_when(text, zone=None):
    """A date, or a time in the time zone of this computer."""
    m = _WHEN.match(text.strip().replace("-", "").replace(":", ""))
    if not m:
        return None
    try:
        y, mo, d = (int(g) for g in m.groups()[:3])
        if m.group(4) is None:
            return datetime.date(y, mo, d)
        t = datetime.datetime(y, mo, d, int(m.group(4)), int(m.group(5)), min(59, int(m.group(6) or 0)))
        if m.group(7):
            return t.replace(tzinfo=datetime.timezone.utc).astimezone().replace(tzinfo=None)
        if zone:
            try:
                from zoneinfo import ZoneInfo
                return t.replace(tzinfo=ZoneInfo(zone)).astimezone().replace(tzinfo=None)
            except Exception:       # Python 3.8, or a name that only the writing program knows
                pass
        return t
    except (ValueError, OverflowError, OSError):
        return None


def parse_length(text):
    m = re.fullmatch(r"([+-])?P(?:(\d+)W)?(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)?", text.strip().upper())
    if not m:
        return None
    w, d, h, mi, s = (int(g or 0) for g in m.groups()[1:])
    t = datetime.timedelta(w * 7 + d, h * 3600 + mi * 60 + s)
    return -t if m.group(1) == "-" else t


def show_when(when):
    if isinstance(when, datetime.datetime):
        return when.strftime("%Y%m%dT%H%M%S") if when.year >= 1000 else "%04d" % when.year + when.strftime("%m%dT%H%M%S")
    return "%04d%02d%02d" % (when.year, when.month, when.day)


def _when_line(name, when):
    return Line(name, show_when(when), {} if isinstance(when, datetime.datetime) else {"VALUE": ["DATE"]})


# ================================================================ files
def read(data):
    """(items, everything else that is in the calendar)"""
    text = decode(data)
    top = components(unfold(text))
    cals = [c for c in top if isinstance(c, tuple) and c[0] == "VCALENDAR"]
    if not cals:
        raise FormatError("BEGIN:VCALENDAR?")
    items, extra = [], []
    for _name, content in cals:
        for c in content:
            if isinstance(c, tuple) and c[0] in ("VEVENT", "VTODO"):
                item = _read_item(c)
                if item is not None:
                    items.append(item)
                    continue
            if isinstance(c, tuple) or c.name not in ("VERSION", "PRODID"):
                extra.append(c)
    return items, extra


def _read_item(comp):
    task = comp[0] == "VTODO"
    it = Item(task=task, uid="-")
    it.uid = ""
    extra, dates, length, skip = [], [], None, []
    for ln in comp[1]:
        if isinstance(ln, tuple):
            alarm = _read_alarm(ln) if ln[0] == "VALARM" and it.alarm is None else None
            if alarm is None:
                extra.append(ln)
            else:
                it.alarm = alarm
            continue
        n, v = ln.name, ln.value
        zone = (ln.params.get("TZID") or [None])[0]
        if n not in _KNOWN:
            extra.append(ln)
        elif n == "UID":
            it.uid = v
        elif n == "SUMMARY":
            it.title = unescape(v).replace("\n", " ")
        elif n in ("DTSTART", "DTEND", "DUE", "RECURRENCE-ID"):
            when = parse_when(v, zone)
            if when is None:
                continue
            dates.append((n, when, ln))
            if n == "RECURRENCE-ID":
                it.instead = when
            elif n == ("DUE" if task else "DTSTART"):
                it.start = when
            elif n == "DTEND":
                it.end = when
            else:
                extra.append(ln)
        elif n == "DURATION":
            length = parse_length(v)
        elif n == "LOCATION":
            it.place = unescape(v).replace("\n", ", ")
        elif n == "DESCRIPTION":
            it.notes = unescape(v)
        elif n == "CATEGORIES":
            it.category = ", ".join(split(v, ","))
        elif n == "RRULE":
            it.rule = v
        elif n == "EXDATE":
            skip += [parse_when(p, zone) for p in v.split(",")]
        elif n == "STATUS":
            it.done = v.upper() == "COMPLETED"
            if v.upper() not in ("COMPLETED", "NEEDS-ACTION"):
                extra.append(ln)
        elif n == "COMPLETED":
            it.finished = parse_when(v)
            it.done = True
        elif n == "PRIORITY" and v.isdigit():
            it.priority = min(9, int(v))
    if not task and it.start is None:
        return None
    if not it.uid:
        it.uid = secrets.token_hex(12) + "@dornix"
    if length is not None and it.end is None and it.start is not None:
        it.end = it.start + length if not (it.all_day and length < DAY) else it.start + DAY
    if it.end is not None and isinstance(it.end, datetime.datetime) != isinstance(it.start, datetime.datetime):
        it.end = None
    it.skip = tuple(s for s in skip if s is not None)
    it.dates = tuple(dates)
    it.extra = tuple(extra)
    return it


def _read_alarm(comp):
    """Minutes before the start, or None if the alarm is something else."""
    lines = {ln.name: ln for ln in comp[1] if isinstance(ln, Line)}
    t = lines.get("TRIGGER")
    if t is None or "RELATED" in t.params or set(lines) - {"TRIGGER", "ACTION", "DESCRIPTION"} or \
            lines.get("ACTION") is not None and lines["ACTION"].value.upper() not in ("DISPLAY", "AUDIO"):
        return None
    length = parse_length(t.value)
    if length is None:
        return None
    return int(-length.total_seconds() // 60)


def dump(items, extra=()):
    content = [Line("VERSION", "2.0"), Line("PRODID", "-//Dornix//Dornix Office//EN")] + list(extra)
    content += [_dump_item(it) for it in items if not it.birthday]
    out = []
    write(("VCALENDAR", content), out)
    return ("\r\n".join(fold(ln) for ln in out) + "\r\n").encode("utf-8", "replace")


def _dump_item(it):
    now = datetime.datetime.now(datetime.timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    out = [Line("UID", it.uid), Line("DTSTAMP", now), Line("SUMMARY", escape(it.title))]
    kept = {n: (when, ln) for n, when, ln in it.dates}      # with their time zones

    def date(name, when):
        if when is None:
            return
        same = kept.get(name)
        out.append(same[1] if same and same[0] == when and type(same[0]) is type(when) else _when_line(name, when))

    if it.task:
        date("DUE", it.start)
        out.append(Line("STATUS", "COMPLETED" if it.done else "NEEDS-ACTION"))
        if it.done:
            t = it.finished or datetime.datetime.now()
            t = t if isinstance(t, datetime.datetime) else datetime.datetime.combine(t, datetime.time())
            out.append(Line("COMPLETED", t.astimezone(datetime.timezone.utc).strftime("%Y%m%dT%H%M%SZ")))
        if it.priority:
            out.append(Line("PRIORITY", str(it.priority)))
    else:
        date("DTSTART", it.start)
        date("DTEND", it.end)
    date("RECURRENCE-ID", it.instead)
    for name, v in (("LOCATION", it.place), ("DESCRIPTION", it.notes)):
        if v:
            out.append(Line(name, escape(v)))
    if it.category:
        out.append(Line("CATEGORIES", ",".join(escape(c.strip()) for c in it.category.split(","))))
    if it.rule:
        out.append(Line("RRULE", it.rule))
    for s in it.skip:
        out.append(_when_line("EXDATE", s))
    out += it.extra
    if it.alarm is not None:
        out.append(("VALARM", [Line("ACTION", "DISPLAY"), Line("DESCRIPTION", escape(it.title)),
                               Line("TRIGGER", ("-PT%dM" if it.alarm >= 0 else "PT%dM") % abs(it.alarm))]))
    return "VTODO" if it.task else "VEVENT", out


class Agenda(FileDoc):
    """A calendar file."""

    EXT = ".ics"
    kind = "calendar"

    def __init__(self, path=None):
        super().__init__(path)
        self.items = {}             # number: Item
        self.extra = []
        self._last = 0
        self._cache = {}

    def load(self, data, ext):
        items, self.extra = read(data) if data.strip() else ([], [])
        self.items = {i: it for i, it in enumerate(items, 1)}
        self._last = len(items)
        self._cache = {}

    def dump(self, ext):
        return dump(self.items.values(), self.extra)

    def is_empty(self):
        return not self.items

    def changed(self):
        self._cache = {}

    # ---------------------------------------------------------------- changes
    def add(self, item):
        self._last += 1
        self.put(self.items, self._last, item)
        return self._last

    def tasks(self):
        """Open ones first: overdue, by date, by importance; then those that are done."""
        far = datetime.date.max
        found = [(n, it) for n, it in self.items.items() if it.task]
        return sorted(found, key=lambda e: (e[1].done, day_of(e[1].start) if e[1].start else far,
                                            e[1].priority or 5, e[1].title.lower()))

    def replaced(self):
        """{uid: starts that another record stands for}"""
        out = {}
        for it in self.items.values():
            if it.instead is not None:
                out.setdefault(it.uid, set()).add(it.instead)
        return out

    def between(self, lo, hi, more=()):
        """{day: [(start, number, item)]} for the days from lo up to hi, events of several days
        on each of them. more: items from elsewhere (birthdays), with numbers below zero."""
        key = lo, hi
        if key not in self._cache:
            if len(self._cache) > 30:
                self._cache = {}
            self._cache[key] = self._between(lo, hi, self.items.items(), self.replaced())
        found = self._cache[key]
        if more:
            found = {d: list(v) for d, v in found.items()}
            for d, v in self._between(lo, hi, more, {}).items():
                found[d] = v + found.get(d, [])
        return found

    @staticmethod
    def _between(lo, hi, items, replaced):
        out = {}
        for n, it in items:
            if it.task or it.start is None:
                continue
            hidden = replaced.get(it.uid) if it.instead is None else None
            for start in occurrences(it, lo, hi):
                if hidden and start in hidden:
                    continue
                d = day_of(start)
                end = start + it.length
                last = day_of(end - (DAY if it.all_day else datetime.timedelta(0, 0, 1))) if end > start else d
                while d <= last and d < hi:
                    if d >= lo:
                        out.setdefault(d, []).append((start, n, it))
                    d += DAY
        for v in out.values():
            v.sort(key=lambda e: (not e[2].all_day, e[0].strftime("%H:%M") if not e[2].all_day else "",
                                  e[2].title.lower()))
        return out
