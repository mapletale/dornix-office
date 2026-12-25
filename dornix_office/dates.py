"""Dates as people type them and as the interface shows them."""

import datetime
import re

from ded.i18n import get_language

_ISO = re.compile(r"(\d{4})-(\d{1,2})-(\d{1,2})$")
_DAY = re.compile(r"(\d{1,2})([./-])(\d{1,2})(?:\2(\d{4}|\d{2}))?\.?$")
_TIME = re.compile(r"(\d{1,2})[:.](\d{2})(?::(\d{2}))?\s*([ap]m?)?$", re.I)
_HOUR = re.compile(r"(\d{1,2})\s*([ap]m?)$", re.I)


def month_first():
    """12/25/2026 in English, 25.12.2026 in Russian and French."""
    return get_language() == "en"


def date_code():
    """The usual date format, as a spreadsheet writes it."""
    return "mm/dd/yyyy" if month_first() else "dd/mm/yyyy" if get_language() == "fr" else "dd.mm.yyyy"


def fmt_date(d):
    return "%s%s%s%s%04d" % (("%02d" % d.month, "/", "%02d" % d.day, "/", d.year) if month_first() else
                             ("%02d" % d.day, "/", "%02d" % d.month, "/", d.year) if get_language() == "fr" else
                             ("%02d" % d.day, ".", "%02d" % d.month, ".", d.year))


def fmt_time(t):
    return "%02d:%02d" % (t.hour, t.minute)


def full_year(y):
    """26 is 2026, 85 is 1985."""
    return y if y >= 100 else y + (2000 if y < 50 else 1900)


_MONTHS = "janfebmaraprmayjunjulaugsepoctnovdec"
_NAME = "(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)"
_WORDS = re.compile(r"(?:(\d{1,2})[- ]%s[-, ]+(\d{4}|\d\d)|%s\.? (\d{1,2}),? +(\d{4}))$" % (_NAME, _NAME), re.I)      # 1-Feb-2020


def parse_date(text, year=True):
    """A date, or None. year=False: a date without a year is not accepted."""
    s = text.strip()
    m = _ISO.match(s)
    if m:
        y, mo, d = map(int, m.groups())
    else:
        m = _WORDS.match(s)
        if m:
            d, name, y, name2, d2, y2 = m.groups()
            mo = _MONTHS.find((name or name2)[:3].lower()) // 3 + 1
            y, d = full_year(int(y or y2)), int(d or d2)
            try:
                return datetime.date(y, mo, d)
            except ValueError:
                return None
        m = _DAY.match(s)
        if not m or (m.group(4) is None and not year):
            return None
        d, mo = int(m.group(1)), int(m.group(3))
        if m.group(2) == "/" and month_first():
            d, mo = mo, d
        y = full_year(int(m.group(4))) if m.group(4) else datetime.date.today().year
    try:
        return datetime.date(y, mo, d)
    except ValueError:
        return None


def parse_time(text):
    s = text.strip()
    m = _TIME.match(s)
    if m:
        h, mi, sec, half = int(m.group(1)), int(m.group(2)), int(m.group(3) or 0), m.group(4)
    else:
        m = _HOUR.match(s)
        if not m:
            if s.isdigit() and int(s) < 24:
                return datetime.time(int(s))
            return None
        h, mi, sec, half = int(m.group(1)), 0, 0, m.group(2)
    if half:
        if not 1 <= h <= 12:
            return None
        h = h % 12 + (12 if half[0] in "pP" else 0)
    try:
        return datetime.time(h, mi, sec)
    except ValueError:
        return None
