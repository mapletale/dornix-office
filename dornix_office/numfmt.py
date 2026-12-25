"""Numbers, dates and money: reading what was typed, showing by an Excel number format."""

import datetime
import math
import re
from decimal import ROUND_HALF_UP, Decimal
from functools import lru_cache

from ded.i18n import _, get_language

from . import dates

EPOCH = datetime.datetime(1899, 12, 30)
MAX_SERIAL = 2958466            # 31.12.9999
MAX_DIGITS = 15

# set by the office from its settings; empty: by the language
_options = {"decimal": "", "currency": ""}

CURRENCY = {"ru": "₽", "fr": "€", "en": "$"}
SYMBOLS = "$€£¥₽₴₸₺₹"


def configure(decimal="", currency=""):
    _options.update(decimal=decimal, currency=currency)


def decimal_mark():
    return _options["decimal"] or ("." if get_language() == "en" else ",")


def group_mark():
    return "," if decimal_mark() == "." else "\u00a0"


def currency():
    return _options["currency"] or CURRENCY.get(get_language(), "$")


def currency_code(symbol=None, digits=2):
    """The number format for money: $1,234.50, but 1 234,50 ₽."""
    symbol = symbol or currency()
    num = "#,##0" + ("." + "0" * digits if digits else "")
    return '"%s"%s' % (symbol, num) if symbol in "$£¥" else '%s "%s"' % (num, symbol)


# ---------------------------------------------------------------- dates as numbers
def to_serial(value):
    """date, datetime or time -> the number of days since 30.12.1899."""
    if isinstance(value, datetime.datetime):
        d = value.replace(tzinfo=None) - EPOCH
        return d.days + (d.seconds + d.microseconds / 1e6) / 86400
    if isinstance(value, datetime.date):
        return (value - EPOCH.date()).days
    if isinstance(value, datetime.time):
        return (value.hour * 3600 + value.minute * 60 + value.second + value.microsecond / 1e6) / 86400
    if isinstance(value, datetime.timedelta):
        return value.total_seconds() / 86400
    raise TypeError(value)


def from_serial(n):
    """A datetime; ValueError if there is no such day."""
    if not 0 <= n < MAX_SERIAL:
        raise ValueError("date")
    return EPOCH + datetime.timedelta(days=math.floor(n), seconds=round((n - math.floor(n)) * 86400))


# ---------------------------------------------------------------- typed text
_NUMBER = re.compile(r"[-+]?(?:\d+(?:[.,]\d*)?|[.,]\d+)(?:[eE][-+]?\d+)?$")
_GROUPS_SPACE = re.compile(r"[-+]?\d{1,3}(?:[ \u00a0\u202f]\d{3})+(?:[.,]\d+)?$")
_GROUPS_COMMA = re.compile(r"[-+]?\d{1,3}(?:,\d{3})+(?:\.\d+)?$")
TRUE_WORDS = {"TRUE", "ИСТИНА", "VRAI"}
FALSE_WORDS = {"FALSE", "ЛОЖЬ", "FAUX"}


def parse_number(text):
    """A number, or None. Understands 1 234,56 and 1,234.56."""
    s = text.strip().replace("\u2212", "-")
    if _GROUPS_SPACE.match(s):
        s = re.sub(r"[ \u00a0\u202f]", "", s).replace(",", ".")
    elif decimal_mark() == "." and _GROUPS_COMMA.match(s):
        s = s.replace(",", "")
    elif _NUMBER.match(s):
        s = s.replace(",", ".")
    else:
        return None
    try:
        v = float(s)
    except ValueError:
        return None
    if math.isinf(v):
        return None
    if re.match(r"[-+]?\d+$", s) and abs(v) < 1e15:
        return int(s)
    return v


def _decimals(text):
    m = re.search(r"[.,](\d+)$", text.strip())
    return min(len(m.group(1)), 10) if m else 0


def parse_input(text):
    """What a person typed into a cell: (value, number format or None). Not for formulas."""
    s = text.strip()
    if not s:
        return (text if text else None), None
    if text.startswith("'"):
        return text[1:], None
    n = parse_number(s)
    if n is not None:
        grouped = re.search(r"\d[ \u00a0\u202f,]\d{3}(?!\d)", s) and not _NUMBER.match(s)
        return n, ("#,##0.00" if _decimals(s) else "#,##0") if grouped else None
    if s.endswith("%"):
        n = parse_number(s[:-1])
        if n is not None:
            return n / 100, "0.00%" if _decimals(s[:-1].strip()) else "0%"
    for sym in SYMBOLS:
        if sym in s:
            rest = s.replace(sym, "", 1)
            n = parse_number(rest)
            if n is not None:
                return n, currency_code(sym, 2 if _decimals(rest) else 0)
    up = s.upper()
    if up in TRUE_WORDS:
        return True, None
    if up in FALSE_WORDS:
        return False, None
    if any(ch.isdigit() for ch in s):
        d = dates.parse_date(s, year=False)
        if d is not None and d.year >= 1900:
            return to_serial(d), "yyyy-mm-dd" if re.match(r"\d{4}-", s) else dates.date_code()
        if ":" in s:
            day, _sep, clock = s.partition(" ")
            d = dates.parse_date(day, year=False)
            t = dates.parse_time(clock) if d else None
            if d and t:
                return to_serial(datetime.datetime.combine(d, t)), dates.date_code() + " hh:mm"
            t = dates.parse_time(s)
            if t:
                return to_serial(t), "hh:mm:ss" if s.count(":") == 2 else "hh:mm"
    return text, None


# ---------------------------------------------------------------- number formats
_TOKEN = re.compile(
    r'"([^"]*)"|\\(.)|_(.)|\*(.)|\[([^\]]*)\]'
    r"|(General)|(AM/PM|A/P)|([yY]+|[mM]+|[dD]+|[hH]+|[sS]+(?:\.0+)?)|(E[+-]0+)|([0#?.,%@/])|(.)", re.S)
_COLORS = {"red", "blue", "green", "yellow", "cyan", "magenta", "white", "black"}


class _Section:
    def __init__(self, code):
        self.color = None
        self.cond = None
        self.kind = "text"          # number, date, general or text
        self.items = []             # (type, text)
        self.elapsed = False
        currency_ = None
        for m in _TOKEN.finditer(code):
            quoted, esc, space, _fill, bracket, general, ampm, date, exp, num, other = m.groups()
            if quoted is not None or esc is not None or other is not None:
                self.items.append(("lit", quoted if quoted is not None else esc if esc is not None else other))
            elif space is not None:
                self.items.append(("lit", " "))
            elif bracket is not None:
                low = bracket.lower()
                c = re.match(r"(<=|>=|<>|<|>|=)\s*(-?[\d.]+)$", bracket)
                if low in _COLORS:
                    self.color = low
                elif c:
                    self.cond = c.group(1), float(c.group(2))
                elif low.startswith("$"):
                    currency_ = bracket[1:].split("-")[0]
                    if currency_:
                        self.items.append(("lit", currency_))
                elif low and set(low) <= {"h"} or low and set(low) <= {"m"} or low and set(low) <= {"s"}:
                    self.items.append(("elapsed", low))
                    self.elapsed = True
            elif general:
                self.items.append(("general", ""))
            elif ampm:
                self.items.append(("ampm", ampm))
            elif date:
                self.items.append(("date", date.lower()))
            elif exp:
                self.items.append(("exp", exp))
            elif num:
                self.items.append(("num" if num != "@" else "at", num))
        kinds = {t for t, _s in self.items}
        if kinds & {"date", "elapsed", "ampm"}:
            self.kind = "date"
            for i in range(len(self.items) - 1, 0, -1):         # [s].000 has parts of a second
                if self.items[i] == ("num", ".") and self.items[i - 1][0] == "elapsed" and self.items[i - 1][1][0] == "s":
                    n = i + 1
                    while n < len(self.items) and self.items[n] == ("num", "0"):
                        n += 1
                    self.items[i - 1:n] = [("elapsed", self.items[i - 1][1] + "." + "0" * (n - i - 1))]
        elif "general" in kinds:
            self.kind = "general"
        elif any(t == "num" and s in "0#?" for t, s in self.items):
            self.kind = "number"
            self._prepare()
        self.has12 = "ampm" in kinds

    def _prepare(self):
        """Take the digits apart: how many before and after the point, scale, percent."""
        whole, frac, seen, percent, scale, comma = "", "", False, 0, 0, False
        fraction = any(t == "num" and s == "/" for t, s in self.items)
        self.fraction = fraction
        last = max(i for i, (t, s) in enumerate(self.items) if t == "num" and s in "0#?")
        for i, (t, s) in enumerate(self.items):
            if t == "lit" and s == "%":
                percent += 1
            if t != "num":
                continue
            if s in "0#?":
                if seen:
                    frac += s
                else:
                    whole += s
            elif s == ".":
                seen = True
            elif s == "%":
                percent += 1
            elif s == ",":
                if i > last:
                    scale += 1
                else:
                    comma = True
        self.whole, self.frac, self.percent, self.scale, self.comma = whole, frac, percent, scale, comma


@lru_cache(maxsize=2000)
def _sections(code):
    parts, cur, quoted, i = [], "", False, 0
    while i < len(code):
        ch = code[i]
        if ch == '"':
            quoted = not quoted
        if ch == "\\" and not quoted:
            cur += code[i:i + 2]
            i += 2
            continue
        if ch == ";" and not quoted:
            parts.append(cur)
            cur = ""
        else:
            cur += ch
        i += 1
    parts.append(cur)
    return [_Section(p) for p in parts]


def is_date_code(code):
    return bool(code) and any(s.kind == "date" for s in _sections(code)[:1])


def general(v, width=None):
    """As Excel shows a number without a format, in at most width characters if possible."""
    if isinstance(v, int) and abs(v) < 10 ** 11:
        return str(v)
    if v == 0:
        return "0"
    digits = 10
    mark = decimal_mark()
    if 1e-5 <= abs(v) < 1e11:
        while True:
            whole = len(str(int(abs(v))))
            s = "%.*f" % (max(0, digits - whole), v)
            if "." in s:
                s = s.rstrip("0").rstrip(".")
            if s in ("-0", ""):
                s = "0"
            if width is None or len(s) <= width or digits <= whole:
                break
            digits -= 1
        return s.replace(".", mark)
    places = 5
    while True:
        m, _e, x = ("%.*E" % (places, v)).partition("E")
        if "." in m:
            m = m.rstrip("0").rstrip(".")
        s = m + "E" + x[0] + x[1:].zfill(2)
        if width is None or len(s) <= width or places == 0:
            return s.replace(".", mark)
        places -= 1


def precise(v):
    """The whole number for editing, without the noise of binary fractions."""
    if isinstance(v, bool):
        return bool_text(v)
    if isinstance(v, int):
        return str(v)
    if v == int(v) and abs(v) < 1e15:
        return str(int(v))
    s = "%.15g" % v
    if float(s) != v:
        s = repr(v)
    return s.upper().replace(".", decimal_mark())


def bool_text(v):
    return _("TRUE") if v else _("FALSE")


def _pick(sections, v):
    """(section, value to show, whether the minus sign is added)"""
    if any(s.cond for s in sections):
        ops = {"<": v.__lt__, ">": v.__gt__, "=": v.__eq__, "<=": v.__le__, ">=": v.__ge__, "<>": v.__ne__}
        for s in sections:
            if s.cond and ops[s.cond[0]](s.cond[1]) is True:
                return s, v
        free = [s for s in sections if not s.cond]
        return (free[0] if free else sections[-1]), v
    n = [s for s in sections[:3]]
    if v < 0 and len(n) > 1:
        return n[1], -v
    if v == 0 and len(n) > 2:
        return n[2], v
    return n[0], v


def show(v, code=None, width=None):
    """(text, color or None). v: a number, bool, text or None."""
    if v is None:
        return "", None
    if isinstance(v, bool):
        return bool_text(v), None
    if isinstance(v, str):
        if code and "@" in code:
            s = _sections(code)
            s = s[3] if len(s) > 3 else s[-1]
            if any(t == "at" for t, _s in s.items):
                return "".join(v if t == "at" else x for t, x in s.items), s.color
        return v, None
    if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
        return "#NUM!", None
    if not code or code == "General" or code == "@":
        return general(v, width), None
    s, x = _pick(_sections(code), v)
    if s.kind == "date":
        try:
            return _show_date(s, x), s.color
        except (ValueError, OverflowError):
            return "#####", None
    if s.kind == "general":
        return "".join(general(x, width) if t == "general" else lit if t == "lit" else ""
                       for t, lit in s.items), s.color
    if s.kind == "number":
        return _show_number(s, x), s.color
    return ("-" if x < 0 and s.items else "") + "".join(lit for t, lit in s.items if t == "lit"), s.color


def round_half(v, digits):
    """Round as people do (2.5 -> 3), looking at the number as it is written."""
    try:
        return Decimal(repr(v)).quantize(Decimal(1).scaleb(-digits), ROUND_HALF_UP)
    except ArithmeticError:
        return Decimal(repr(v))


def _show_number(s, v):
    if getattr(s, "fraction", False):
        return _show_fraction(v)
    exp = next((x for t, x in s.items if t == "exp"), None)
    if s.percent:
        v = float(Decimal(repr(v)) * 100 ** s.percent)
    if s.scale:
        v = v / 1000 ** s.scale
    power = 0
    if exp and v:
        power = math.floor(math.log10(abs(v)))
        v = v / 10 ** power
        if abs(round_half(v, len(s.frac))) >= 10:
            v, power = v / 10, power + 1
    d = round_half(v, len(s.frac))
    minus = d < 0
    whole, _p, frac = format(abs(d), "f").partition(".")
    need = len(s.whole) - len(s.whole.lstrip("#")) if "0" in s.whole else len(s.whole)
    whole = whole.lstrip("0").rjust(len(s.whole) - need, "0")
    if s.comma:
        whole = re.sub(r"(?<=\d)(?=(\d{3})+$)", lambda _m: group_mark(), whole)
    keep = len(s.frac.rstrip("#").rstrip("?")) if "0" in s.frac else 0
    while len(frac) > keep and frac.endswith("0"):
        frac = frac[:-1]
    text = whole + (decimal_mark() + frac if frac else decimal_mark() if s.frac and "0" in s.frac else "")
    out, done = [], False
    for t, x in s.items:
        if t == "lit":
            out.append(x)
        elif t == "num" and x == "%":
            out.append("%")
        elif t == "exp":
            out.append("E%s%s" % ("-" if power < 0 else "+" if x[1] == "+" else "",
                                  str(abs(power)).zfill(len(x) - 2)))
        elif t == "num" and not done and x != ",":
            out.append(text)
            done = True
    return ("-" if minus else "") + "".join(out)


def _show_fraction(v):
    from fractions import Fraction
    f = Fraction(abs(v)).limit_denominator(99)
    whole, rest = divmod(f.numerator, f.denominator)
    parts = [str(whole)] if whole or not rest else []
    if rest:
        parts.append("%d/%d" % (rest, f.denominator))
    return ("-" if v < 0 else "") + " ".join(parts)


def _show_date(s, v):
    if s.elapsed:
        digits = max((len(x) - x.index(".") - 1 for k, x in s.items if k in ("date", "elapsed") and "." in x), default=0)
        exact = round(abs(v) * 86400, digits)
        sign, total = ("-" if v < 0 else ""), int(exact)
        t = datetime.datetime(1900, 1, 1) + datetime.timedelta(seconds=total % 86400, microseconds=round((exact - total) * 1000000))
    else:
        t = from_serial(v)
        sign = total = 0
    out = [sign] if sign else []
    minutes = False                 # after hours "mm" means minutes
    for i, (kind, x) in enumerate(s.items):
        if kind == "elapsed":
            n = {"h": total // 3600, "m": total // 60, "s": total}[x[0]]
            out.append(str(n).zfill(len(x.split(".")[0])))
            if "." in x:
                out.append("." + ("%06d" % t.microsecond)[:len(x) - x.index(".") - 1])
            minutes = x[0] == "h"
        elif kind == "ampm":
            out.append("AM" if t.hour < 12 else "PM")
        elif kind != "date":
            out.append(x if kind in ("lit", "num") else "")
        elif x[0] == "y":
            out.append("%02d" % (t.year % 100) if len(x) <= 2 else "%04d" % t.year)
        elif x[0] == "d":
            if len(x) >= 3:
                name = (_("Mo Tu We Th Fr Sa Su") if len(x) == 3 else
                        _("Monday Tuesday Wednesday Thursday Friday Saturday Sunday")).split()[t.weekday()]
                out.append(name)
            else:
                out.append(str(t.day).zfill(len(x)))
        elif x[0] == "h":
            h = (t.hour % 12 or 12) if s.has12 else t.hour
            out.append(str(h).zfill(min(len(x), 2)))
            minutes = True
        elif x[0] == "s":
            out.append(str(t.second).zfill(min(len(x.split(".")[0]), 2)))
            if "." in x:
                out.append("." + ("%06d" % t.microsecond)[:len(x) - x.index(".") - 1])
            minutes = False
        else:
            later = next((y for k, y in s.items[i + 1:] if k == "date"), "")
            if len(x) <= 2 and (minutes or s.elapsed or later.startswith("s")):
                out.append(str(t.minute).zfill(len(x)))
                minutes = False
            elif len(x) <= 2:
                out.append(str(t.month).zfill(len(x)))
            else:
                name = _("January February March April May June July August September October "
                         "November December").split()[t.month - 1]
                out.append(name[:3] if len(x) == 3 else name)
    return "".join(out)


def presets():
    """Formats offered in the menu: (code, name)."""
    d = dates.date_code()
    return [(None, _("General")), ("0", _("Whole number")), ("0.00", _("Two decimals")),
            ("#,##0", _("Thousands")), ("#,##0.00", _("Thousands, two decimals")),
            (currency_code(), _("Currency")), (currency_code(digits=0), _("Currency, whole")),
            ("#,##0.00;[Red]-#,##0.00", _("Negative in red")),
            ("0%", _("Percent")), ("0.00%", _("Percent, two decimals")), ("0.00E+00", _("Scientific")),
            ("# ?/?", _("Fraction")),
            (d, _("Date")), ("d mmmm yyyy", _("Date in words")), ("yyyy-mm-dd", _("Date, ISO")),
            ("mmmm yyyy", _("Month and year")), ("dddd", _("Day of the week")),
            ("hh:mm", _("Time")), ("[h]:mm", _("Hours over 24")), (d + " hh:mm", _("Date and time")),
            ("@", _("Text"))]
