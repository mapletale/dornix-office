"""The functions of the spreadsheet, named and working as in Excel."""

import calendar
import datetime
import math
import random
import re
import statistics

from . import numfmt
from .formula import (DIV0, NA, NUM, REF, VALUE, Area, Arr, FormulaError, XlError, boolean, broadcast, cell_name,
                      col_name, compare, finite, number, parse_range, quote_sheet, text)

FUNCS = {}
MANY = 255
# Excel 2010 and later write these with a prefix
NEW_IN_2010 = set("""CONCAT IFS IFNA MAXIFS MINIFS SWITCH TEXTJOIN XLOOKUP XMATCH STDEV.S STDEV.P VAR.S VAR.P
MODE.SNGL RANK.EQ PERCENTILE.INC QUARTILE.INC DAYS ISOWEEKNUM XOR NUMBERVALUE UNICODE UNICHAR FORMULATEXT
CEILING.MATH FLOOR.MATH NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV PDURATION RRI SHEET SHEETS""".split())


class Func:
    __slots__ = ("name", "fn", "low", "high", "refs", "lazy", "group", "args")


def func(names, args, group, refs=False, lazy=False):
    """args: how the arguments are shown; [x] is optional, "..." repeats the last one."""
    parts = [a.strip() for a in args.split(",")] if args else []
    low = sum(1 for a in parts if not a.startswith("[") and a != "...")
    high = MANY if "..." in parts else len(parts)

    def wrap(fn):
        for i, name in enumerate(names.split()):
            f = Func()
            f.name, f.fn, f.low, f.high, f.refs, f.lazy, f.args = name, fn, low, high, refs, lazy, args
            f.group = group if i == 0 else None         # other names are not listed
            FUNCS[name] = f
        return fn
    return wrap


# ---------------------------------------------------------------- arguments
def _nums(args, strict=True):
    """Numbers among the arguments: in cells texts and TRUE do not count, typed ones do."""
    out = []
    for a in args:
        if isinstance(a, Arr):
            for v in a.flat():
                t = type(v)
                if t is int or t is float:
                    out.append(v)
                elif isinstance(v, XlError) and strict:
                    raise v
        elif a is not None or strict:
            out.append(number(a))
    return out


def _nums_a(args):
    """For AVERAGEA and the like: a text is 0, TRUE is 1."""
    out = []
    for a in args:
        for v in a.flat() if isinstance(a, Arr) else [a]:
            if isinstance(v, XlError):
                raise v
            if v is not None:
                out.append(0 if isinstance(v, str) else v + 0)
    return out


def _all(args):
    for a in args:
        if isinstance(a, Arr):
            yield from a.flat()
        else:
            yield a


def _one(a):
    """A single value from an argument that may be a reference."""
    v = a.first() if isinstance(a, Arr) else a
    if isinstance(v, XlError):
        raise v
    return v


def _num(a, default=None):
    v = _one(a)
    if v is None and default is not None:
        return default
    return number(v)


def _int(a, default=None):
    return math.floor(_num(a, default))


def _table(a):
    if not isinstance(a, Arr):
        a = Arr([[a]])
    return a


def _fsum(nums):
    return finite(math.fsum(nums) if any(type(n) is float for n in nums) else sum(nums))


# ---------------------------------------------------------------- mathematics
@func("SUM", "number, ...", "math", refs=True)
def _sum(*a):
    return _fsum(_nums(a))


@func("PRODUCT", "number, ...", "math", refs=True)
def _product(*a):
    n = _nums(a)
    p = 1
    for x in n:
        p *= x
    return finite(p) if n else 0


@func("SUMPRODUCT", "array, ...", "math", refs=True)
def _sumproduct(*a):
    a = [_table(x) for x in a]
    if len({(x.height, x.width) for x in a}) > 1:
        raise VALUE
    total = []
    for vals in zip(*(x.flat() for x in ([Arr(x.rows) for x in a]))):
        p = 1
        for v in vals:
            if isinstance(v, XlError):
                raise v
            p *= v if type(v) in (int, float) else int(v) if len(a) == 1 and isinstance(v, bool) else 0
        total.append(p)
    return _fsum(total)


@func("SUMSQ", "number, ...", "math", refs=True)
def _sumsq(*a):
    return _fsum([x * x for x in _nums(a)])


def _simple(names, args, fn, group="math"):
    @func(names, args, group)
    def run(*a):
        try:
            return finite(fn(*[number(x) for x in a]))
        except ValueError:
            raise NUM
    return run


_simple("ABS", "number", abs)
_simple("SQRT", "number", math.sqrt)
_simple("EXP", "number", math.exp)
_simple("LN", "number", math.log)
_simple("LOG10", "number", math.log10)
_simple("PI", "", lambda: math.pi)
_simple("SIN", "angle", math.sin)
_simple("COS", "angle", math.cos)
_simple("TAN", "angle", math.tan)
_simple("ASIN", "number", math.asin)
_simple("ACOS", "number", math.acos)
_simple("ATAN", "number", math.atan)
_simple("SINH", "number", math.sinh)
_simple("COSH", "number", math.cosh)
_simple("TANH", "number", math.tanh)
_simple("DEGREES", "angle", math.degrees)
_simple("RADIANS", "angle", math.radians)
_simple("SIGN", "number", lambda x: (x > 0) - (x < 0))
_simple("INT", "number", math.floor)
_simple("GAMMALN", "number", math.lgamma)


@func("ATAN2", "x, y", "math")
def _atan2(x, y):
    x, y = number(x), number(y)
    if x == 0 and y == 0:
        raise DIV0
    return math.atan2(y, x)


@func("LOG", "number, [base]", "math")
def _log(x, base=10):
    x, base = number(x), number(base)
    if x <= 0 or base <= 0:
        raise NUM
    if base == 1:
        raise DIV0
    return math.log10(x) if base == 10 else math.log(x, base)


@func("POWER", "number, power", "math")
def _power(x, y):
    try:
        return finite(float(number(x)) ** number(y))
    except ZeroDivisionError:
        raise DIV0


def _round(x, digits, how):
    """how: "half", "up" (away from zero) or "down"."""
    x, digits = number(x), int(number(digits))
    if digits > 300 or digits < -300:
        return x if digits > 0 else 0
    from decimal import ROUND_DOWN, ROUND_HALF_UP, ROUND_UP, Decimal, localcontext
    with localcontext() as ctx:
        ctx.prec = 400
        d = Decimal(repr(float("%.15g" % x)))
        r = d.quantize(Decimal(1).scaleb(-digits), {"half": ROUND_HALF_UP, "up": ROUND_UP, "down": ROUND_DOWN}[how])
        return int(r) if digits <= 0 and abs(r) < 10 ** 15 else float(r)


func("ROUND", "number, digits", "math")(lambda x, d: _round(x, d, "half"))
func("ROUNDUP", "number, digits", "math")(lambda x, d: _round(x, d, "up"))
func("ROUNDDOWN", "number, digits", "math")(lambda x, d: _round(x, d, "down"))
func("TRUNC", "number, [digits]", "math")(lambda x, d=0: _round(x, d, "down"))


def _step(x, step, fn):
    x, step = number(x), number(step)
    if step == 0:
        return 0
    q = float("%.13g" % (x / step))
    return finite(float("%.15g" % (fn(q) * step)))


@func("MROUND", "number, step", "math")
def _mround(x, step):
    if number(x) * number(step) < 0:
        raise NUM
    return _step(x, step, lambda q: math.floor(q + 0.5))


@func("CEILING CEILING.MATH", "number, [step]", "math")
def _ceiling(x, step=1):
    return _step(x, abs(number(step)), math.ceil)


@func("FLOOR FLOOR.MATH", "number, [step]", "math")
def _floor(x, step=1):
    return _step(x, abs(number(step)), math.floor)


@func("MOD", "number, divisor", "math")
def _mod(a, b):
    a, b = number(a), number(b)
    if b == 0:
        raise DIV0
    r = a - b * math.floor(a / b)
    return 0 if abs(r) < 1e-14 * abs(b) or abs(r - b) < 1e-14 * abs(b) else r


@func("QUOTIENT", "number, divisor", "math")
def _quotient(a, b):
    if number(b) == 0:
        raise DIV0
    return int(number(a) / number(b))


@func("EVEN", "number", "math")
def _even(x):
    x = number(x)
    return int(math.copysign(math.ceil(abs(x) / 2) * 2, x))


@func("ODD", "number", "math")
def _odd(x):
    x = number(x)
    n = math.ceil(abs(x))
    return int(math.copysign(n if n % 2 else n + 1, x))


@func("GCD", "number, ...", "math", refs=True)
def _gcd(*a):
    g = 0
    for x in _nums(a):
        g = math.gcd(g, int(x))
    return g


@func("LCM", "number, ...", "math", refs=True)
def _lcm(*a):
    m = 1
    for x in _nums(a):
        x = int(x)
        if x == 0:
            return 0
        m = m * x // math.gcd(m, x)
    return finite(m)


@func("FACT", "number", "math")
def _fact(x):
    x = int(number(x))
    if not 0 <= x <= 170:
        raise NUM
    return finite(math.factorial(x))


def _comb(n, k):
    n, k = int(number(n)), int(number(k))
    if not 0 <= k <= n or n > 10000:
        raise NUM
    return math.factorial(n) // math.factorial(k) // math.factorial(n - k)


func("COMBIN", "number, chosen", "math")(lambda n, k: finite(_comb(n, k)))
func("PERMUT", "number, chosen", "math")(lambda n, k: finite(_comb(n, k) * math.factorial(int(number(k)))))
func("RAND", "", "math")(lambda: random.random())


@func("RANDBETWEEN", "from, to", "math")
def _randbetween(a, b):
    a, b = math.ceil(number(a)), math.floor(number(b))
    if a > b:
        raise NUM
    return random.randint(a, b)


_ROMAN = [(1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
          (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")]


@func("ROMAN", "number, [form]", "math")
def _roman(x, form=0):
    n = int(number(x))
    if not 0 <= n < 4000:
        raise VALUE
    form = 4 if form is False else 0 if form is True else int(number(form))
    if not 0 <= form <= 4:
        raise VALUE
    s, table = "", dict(_ROMAN)            # shorter forms: 499 is LDVLIV, XDIX, VDIV or ID
    pairs = {1: [(495, "VD"), (45, "VL"), (95, "VC"), (450, "LD"), (950, "LM")], 2: [(490, "XD"), (99, "IC"), (49, "IL"), (990, "XM")],
             3: [(995, "VM")], 4: [(499, "ID"), (999, "IM")]}
    for k in range(1, form + 1):
        table.update(pairs[k])
    for v, r in sorted(table.items(), reverse=True):
        s += r * (n // v)
        n %= v
    return s


@func("ARABIC", "text", "math")
def _arabic(s):
    s, n = text(s).strip().upper(), 0
    while s:
        for v, r in _ROMAN:
            if s.startswith(r):
                n, s = n + v, s[len(r):]
                break
        else:
            raise VALUE
    return n


@func("BASE", "number, radix, [length]", "math")
def _base(x, radix, length=0):
    n, radix, s = int(number(x)), int(number(radix)), ""
    if n < 0 or not 2 <= radix <= 36:
        raise NUM
    while n:
        n, d = divmod(n, radix)
        s = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"[d] + s
    return (s or "0").zfill(min(int(number(length)), 255))


@func("DECIMAL", "text, radix", "math")
def _decimal(s, radix):
    try:
        return finite(int(text(s), int(number(radix))))
    except ValueError:
        raise NUM


func("DEC2BIN", "number", "math")(lambda x: _base(x, 2) if number(x) >= 0 else _twos(x, 2, 10))
func("DEC2HEX", "number", "math")(lambda x: _base(x, 16) if number(x) >= 0 else _twos(x, 16, 10))
func("BIN2DEC", "number", "math")(lambda x: _untwos(x, 2, 10))
func("HEX2DEC", "number", "math")(lambda x: _untwos(x, 16, 10))


def _twos(x, radix, digits):
    n = int(number(x)) + radix ** digits
    if n < radix ** digits // 2:
        raise NUM
    return _base(n, radix)


def _untwos(x, radix, digits):
    s = text(x)
    try:
        n = int(s, radix)
    except ValueError:
        raise NUM
    if len(s) > digits:
        raise NUM
    return n - radix ** digits if n >= radix ** digits // 2 else n


@func("SUBTOTAL", "function, range, ...", "math", lazy=True)
def _subtotal(eng, sheet, code, *args):
    """Hidden (filtered) rows and other subtotals do not count."""
    code = int(number(eng.ev(code, sheet)))
    names = ["AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "PRODUCT", "STDEV", "STDEVP", "SUM", "VAR", "VARP"]
    if code % 100 not in range(1, 12) or code // 100 > 1:
        raise VALUE
    vals = []
    for a in args:
        area = eng.ref(a, sheet)
        if not isinstance(area, Area):
            raise VALUE
        r1, c1, r2, c2 = area.used()
        hidden = area.sheet.hidden_rows
        for r in range(r1, r2 + 1):
            if r in hidden:
                continue
            for c in range(c1, c2 + 1):
                cell = area.sheet.cells.get((r, c))
                if cell is not None and not (isinstance(cell.v, str) and cell.v.upper().startswith("=SUBTOTAL(")):
                    vals.append(eng.value(area.sheet, r, c))
    return FUNCS[names[code % 100 - 1]].fn(Arr([vals]))


# ---------------------------------------------------------------- statistics
def _stat(names, args, fn, need=1):
    @func(names, args, "stat", refs=True)
    def run(*a):
        n = _nums(a)
        if len(n) < need:
            raise DIV0
        return finite(fn(n))
    return run


_stat("AVERAGE", "number, ...", lambda n: math.fsum(n) / len(n))
_stat("STDEV STDEV.S", "number, ...", statistics.stdev, 2)
_stat("STDEVP STDEV.P", "number, ...", statistics.pstdev)
_stat("VAR VAR.S", "number, ...", statistics.variance, 2)
_stat("VARP VAR.P", "number, ...", statistics.pvariance)
_stat("AVEDEV", "number, ...", lambda n: math.fsum(abs(x - math.fsum(n) / len(n)) for x in n) / len(n))
_stat("DEVSQ", "number, ...", lambda n: math.fsum((x - math.fsum(n) / len(n)) ** 2 for x in n))


@func("MEDIAN", "number, ...", "stat", refs=True)
def _median(*a):
    n = _nums(a)
    if not n:
        raise NUM
    return statistics.median(n)


@func("MODE MODE.SNGL", "number, ...", "stat", refs=True)
def _mode(*a):
    n = _nums(a)
    count = {}
    for x in n:
        count[x] = count.get(x, 0) + 1
    best = max(count.values(), default=0)
    if best < 2:
        raise NA
    return next(x for x in n if count[x] == best)


@func("GEOMEAN", "number, ...", "stat", refs=True)
def _geomean(*a):
    n = _nums(a)
    if not n or min(n) <= 0:
        raise NUM
    return math.exp(math.fsum(map(math.log, n)) / len(n))


@func("HARMEAN", "number, ...", "stat", refs=True)
def _harmean(*a):
    n = _nums(a)
    if not n or min(n) <= 0:
        raise NUM
    return len(n) / math.fsum(1 / x for x in n)


func("MAX", "number, ...", "stat", refs=True)(lambda *a: max(_nums(a), default=0))
func("MIN", "number, ...", "stat", refs=True)(lambda *a: min(_nums(a), default=0))
func("MAXA", "value, ...", "stat", refs=True)(lambda *a: max(_nums_a(a), default=0))
func("MINA", "value, ...", "stat", refs=True)(lambda *a: min(_nums_a(a), default=0))
func("COUNTA", "value, ...", "stat", refs=True)(lambda *a: sum(1 for v in _all(a) if v is not None))


@func("AVERAGEA", "value, ...", "stat", refs=True)
def _averagea(*a):
    n = _nums_a(a)
    if not n:
        raise DIV0
    return math.fsum(n) / len(n)


@func("COUNT", "value, ...", "stat", refs=True)
def _count(*a):
    n = 0
    for x in a:
        if isinstance(x, Arr):
            n += sum(1 for v in x.flat() if type(v) in (int, float))
        else:
            try:
                number(x)
                n += 1
            except XlError:
                pass
    return n


@func("COUNTBLANK", "range", "stat", refs=True)
def _countblank(a):
    a = _table(a)
    return a.height * a.width - sum(1 for v in a.flat() if v is not None and v != "")


def _kth(a, k, largest):
    n = sorted(_nums([a]), reverse=largest)
    k = math.ceil(_num(k))
    if not 1 <= k <= len(n):
        raise NUM
    return n[k - 1]


func("LARGE", "range, k", "stat", refs=True)(lambda a, k: _kth(a, k, True))
func("SMALL", "range, k", "stat", refs=True)(lambda a, k: _kth(a, k, False))


@func("RANK RANK.EQ", "number, range, [ascending]", "stat", refs=True)
def _rank(x, a, up=0):
    x, n = _num(x), _nums([a])
    if x not in n:
        raise NA
    return 1 + sum(1 for v in n if (v < x if _num(up, 0) else v > x))


@func("PERCENTILE PERCENTILE.INC", "range, share", "stat", refs=True)
def _percentile(a, p):
    n, p = sorted(_nums([a])), _num(p)
    if not n or not 0 <= p <= 1:
        raise NUM
    i = p * (len(n) - 1)
    k = math.floor(i)
    return n[k] if k + 1 >= len(n) else n[k] + (n[k + 1] - n[k]) * (i - k)


func("QUARTILE QUARTILE.INC", "range, quarter", "stat", refs=True)(lambda a, q: _percentile(a, _int(q) / 4))


def _pairs(a, b):
    a, b = _table(a), _table(b)
    if a.height * a.width != b.height * b.width:
        raise NA
    out = []
    for x, y in zip((v for r in a.rows for v in r), (v for r in b.rows for v in r)):
        for v in (x, y):
            if isinstance(v, XlError):
                raise v
        if type(x) in (int, float) and type(y) in (int, float):
            out.append((x, y))
    if not out:
        raise DIV0
    return out


def _line(ys, xs):
    p = _pairs(ys, xs)
    mx, my = math.fsum(x for _y, x in p) / len(p), math.fsum(y for y, _x in p) / len(p)
    sxx = math.fsum((x - mx) ** 2 for _y, x in p)
    syy = math.fsum((y - my) ** 2 for y, _x in p)
    sxy = math.fsum((x - mx) * (y - my) for y, x in p)
    return mx, my, sxx, syy, sxy, len(p)


@func("CORREL PEARSON", "range1, range2", "stat", refs=True)
def _correl(a, b):
    _mx, _my, sxx, syy, sxy, _n = _line(a, b)
    return sxy / math.sqrt(sxx * syy) if sxx and syy else _div0()


@func("SLOPE", "known_y, known_x", "stat", refs=True)
def _slope(y, x):
    _mx, _my, sxx, _syy, sxy, _n = _line(y, x)
    return sxy / sxx if sxx else _div0()


@func("INTERCEPT", "known_y, known_x", "stat", refs=True)
def _intercept(y, x):
    mx, my, sxx, _syy, sxy, _n = _line(y, x)
    return my - mx * sxy / sxx if sxx else _div0()


@func("RSQ", "known_y, known_x", "stat", refs=True)
def _rsq(y, x):
    return _correl(y, x) ** 2


@func("FORECAST", "x, known_y, known_x", "stat", refs=True)
def _forecast(x, ys, xs):
    return _intercept(ys, xs) + _slope(ys, xs) * _num(x)


@func("COVAR", "range1, range2", "stat", refs=True)
def _covar(a, b):
    line = _line(a, b)
    return line[4] / line[5]


def _div0():
    raise DIV0


@func("NORMDIST NORM.DIST", "x, mean, deviation, cumulative", "stat")
def _normdist(x, mean, dev, cum):
    x, mean, dev = number(x), number(mean), number(dev)
    if dev <= 0:
        raise NUM
    z = (x - mean) / dev
    return (1 + math.erf(z / math.sqrt(2))) / 2 if boolean(cum) else math.exp(-z * z / 2) / dev / math.sqrt(2 * math.pi)


@func("NORMINV NORM.INV", "probability, mean, deviation", "stat")
def _norminv(p, mean, dev):
    p = number(p)
    if not 0 < p < 1 or number(dev) <= 0:
        raise NUM
    return statistics.NormalDist(number(mean), number(dev)).inv_cdf(p)


func("NORMSDIST", "z", "stat")(lambda z: _normdist(z, 0, 1, True))
func("NORMSINV NORM.S.INV", "probability", "stat")(lambda p: _norminv(p, 0, 1))
func("STANDARDIZE", "x, mean, deviation", "stat")(
    lambda x, m, d: (number(x) - number(m)) / number(d) if number(d) > 0 else _div0())


# ---------------------------------------------------------------- conditions
def _wild(pattern):
    """* and ? in a condition; ~* is a real star. None if there are none."""
    if not re.search(r"[*?~]", pattern):
        return None
    out, i = "", 0
    while i < len(pattern):
        ch = pattern[i]
        if ch == "~" and pattern[i + 1:i + 2] in ("*", "?", "~"):
            out += re.escape(pattern[i + 1])
            i += 1
        else:
            out += ".*" if ch == "*" else "." if ch == "?" else re.escape(ch)
        i += 1
    return re.compile(out + r"\Z", re.I | re.S)


def criterion(cond):
    """A test for SUMIF and the like: 5, ">3", "a*", "<>"."""
    if isinstance(cond, Arr):
        cond = cond.first()
    if isinstance(cond, XlError):
        return lambda v: v == cond
    op, val = "=", cond
    if isinstance(cond, str):
        m = re.match(r"(<=|>=|<>|<|>|=)?(.*)\Z", cond, re.S)
        op, val = m.group(1) or "=", m.group(2)
        if val == "" and m.group(1):
            if op == "=":
                return lambda v: v is None
            if op == "<>":
                return lambda v: v is not None
        n = numfmt.parse_input(val)[0] if val else val
        if n is not None and not isinstance(n, str):
            val = n
    if val is None:
        val = 0
    if isinstance(val, str):
        rx = _wild(val)
        if op in ("=", "<>"):
            low = val.lower()

            def same(v):
                if val == "":
                    return v is None or v == ""
                return isinstance(v, str) and (rx.match(v) is not None if rx else v.lower() == low)
            return same if op == "=" else lambda v: not same(v)
        return lambda v: isinstance(v, str) and _holds(op, compare(v, val))
    kinds = (bool,) if isinstance(val, bool) else (int, float)

    def test(v):
        if type(v) not in kinds:
            if isinstance(v, str) and not isinstance(val, bool) and op == "=":
                return numfmt.parse_number(v) == val
            return op == "<>"
        return _holds(op, compare(v, val))
    return test


def _holds(op, r):
    return {"=": r == 0, "<>": r != 0, "<": r < 0, ">": r > 0, "<=": r <= 0, ">=": r >= 0}[op]


def _matching(pairs, values=None):
    """Values in the places where all the conditions hold."""
    areas = [_table(a) for a in pairs[::2]]
    tests = [criterion(c) for c in pairs[1::2]]
    if len(areas) != len(tests):
        raise VALUE
    h, w = areas[0].height, areas[0].width
    if any((a.height, a.width) != (h, w) for a in areas):
        raise VALUE
    rows = [a.rows for a in areas]
    if values is not None:
        if isinstance(values, Area) and (values.height, values.width) != (h, w):
            values = Area(values.engine, values.sheet, values.r1, values.c1, values.r1 + h - 1, values.c1 + w - 1)
        vrows = values.rows
    # where the cells of the first range end, the others may go on
    n = max(len(r) for r in rows + ([vrows] if values is not None else []))
    m = max(len(r[0]) for r in rows if r)

    def cell(t, i, j):
        return t[i][j] if i < len(t) and j < len(t[i]) else None
    for i in range(min(n, h)):
        for j in range(min(m, w)):
            if all(t(cell(r, i, j)) for r, t in zip(rows, tests)):
                yield cell(vrows, i, j) if values is not None else None


def _picked(pairs, values):
    out = []
    for v in _matching(pairs, values):
        if isinstance(v, XlError):
            raise v
        if type(v) in (int, float):
            out.append(v)
    return out


@func("SUMIF", "range, condition, [sum_range]", "math", refs=True)
def _sumif(a, cond, values=None):
    return _fsum(_picked([a, cond], _table(a if values is None else values)))


@func("SUMIFS", "sum_range, range, condition, ...", "math", refs=True)
def _sumifs(values, *pairs):
    return _fsum(_picked(pairs, _table(values)))


@func("COUNTIF", "range, condition", "stat", refs=True)
def _countif(a, cond):
    a, test = _table(a), criterion(cond)
    n = sum(1 for v in a.flat() if test(v))
    if test(None) and isinstance(a, Area):      # empty cells outside of the used part count too
        r1, c1, r2, c2 = a.used()
        cells = a.sheet.cells
        there = sum(1 for k in cells if r1 <= k[0] <= r2 and c1 <= k[1] <= c2 and test(a.engine.value(a.sheet, *k)))
        filled = sum(1 for k in cells if r1 <= k[0] <= r2 and c1 <= k[1] <= c2)
        n = there + a.height * a.width - filled
    return n


@func("COUNTIFS", "range, condition, ...", "stat", refs=True)
def _countifs(*pairs):
    if len(pairs) == 2:
        return _countif(*pairs)
    return sum(1 for _v in _matching(pairs))


@func("AVERAGEIF", "range, condition, [average_range]", "stat", refs=True)
def _averageif(a, cond, values=None):
    n = _picked([a, cond], _table(a if values is None else values))
    return math.fsum(n) / len(n) if n else _div0()


@func("AVERAGEIFS", "average_range, range, condition, ...", "stat", refs=True)
def _averageifs(values, *pairs):
    n = _picked(pairs, _table(values))
    return math.fsum(n) / len(n) if n else _div0()


func("MAXIFS", "max_range, range, condition, ...", "stat", refs=True)(
    lambda v, *p: max(_picked(p, _table(v)), default=0))
func("MINIFS", "min_range, range, condition, ...", "stat", refs=True)(
    lambda v, *p: min(_picked(p, _table(v)), default=0))


# ---------------------------------------------------------------- logic
def _arg(eng, sheet, node):
    return None if node is None else eng.ev(node, sheet)


@func("IF", "test, then, [else]", "logic", lazy=True)
def _if(eng, sheet, test, yes, no=("val", False)):
    t = _arg(eng, sheet, test)
    if isinstance(t, Arr) and not (t.height == t.width == 1):
        a, b = _safe(eng, sheet, yes), _safe(eng, sheet, no)
        return broadcast(lambda c, x, y: _raise(x if boolean(_raise(c)) else y), t, a, b)
    v = _arg(eng, sheet, yes if boolean(_one(t)) else no)
    return 0 if v is None else v


def _raise(v):
    if isinstance(v, XlError):
        raise v
    return v


def _safe(eng, sheet, node):
    try:
        return _arg(eng, sheet, node)
    except XlError as e:
        return Arr([[e]])


@func("IFS", "test, value, ...", "logic", lazy=True)
def _ifs(eng, sheet, *a):
    for test, val in zip(a[::2], a[1::2]):
        if boolean(_one(_arg(eng, sheet, test))):
            return _arg(eng, sheet, val)
    raise NA


@func("SWITCH", "value, case, result, ...", "logic", lazy=True)
def _switch(eng, sheet, what, *a):
    v = _one(_arg(eng, sheet, what))
    for case, res in zip(a[::2], a[1::2]):
        if compare(v, _one(_arg(eng, sheet, case))) == 0:
            return _arg(eng, sheet, res)
    if len(a) % 2:
        return _arg(eng, sheet, a[-1])
    raise NA


def _iferror(eng, sheet, val, other, only=None):
    try:
        v = _arg(eng, sheet, val)
    except XlError as e:
        if only is not None and e != only:
            raise
        return _arg(eng, sheet, other)
    if isinstance(v, Arr):
        w = _safe(eng, sheet, other)
        return broadcast(lambda x, y: _raise(y if isinstance(x, XlError) and (only is None or x == only) else x), v, w)
    return v


func("IFERROR", "value, if_error", "logic", lazy=True)(_iferror)
func("IFNA", "value, if_na", "logic", lazy=True)(lambda e, s, v, o: _iferror(e, s, v, o, NA))


def _bools(a):
    out = []
    for x in a:
        if isinstance(x, Arr):
            out += [boolean(_raise(v)) for v in x.flat() if v is not None and not isinstance(v, str)]
        else:
            out.append(boolean(x))
    if not out:
        raise VALUE
    return out


func("AND", "test, ...", "logic", refs=True)(lambda *a: all(_bools(a)))
func("OR", "test, ...", "logic", refs=True)(lambda *a: any(_bools(a)))
func("XOR", "test, ...", "logic", refs=True)(lambda *a: sum(_bools(a)) % 2 == 1)
func("NOT", "test", "logic")(lambda x: not boolean(x))
func("TRUE", "", "logic")(lambda: True)
func("FALSE", "", "logic")(lambda: False)


# ---------------------------------------------------------------- text
func("LEN", "text", "text")(lambda s: len(text(s)))
func("LOWER", "text", "text")(lambda s: text(s).lower())
func("UPPER", "text", "text")(lambda s: text(s).upper())
func("TRIM", "text", "text")(lambda s: " ".join(p for p in text(s).split(" ") if p))
func("CLEAN", "text", "text")(lambda s: "".join(ch for ch in text(s) if ch >= " "))
func("T", "value", "text")(lambda v: v if isinstance(v, str) else "")


@func("PROPER", "text", "text")
def _proper(s):
    return re.sub(r"[^\W\d_]+", lambda m: m.group()[0].upper() + m.group()[1:].lower(), text(s))


def _count_arg(n):
    n = int(number(n))
    if n < 0:
        raise VALUE
    return n


@func("LEFT", "text, [count]", "text")
def _left(s, n=1):
    return text(s)[:_count_arg(n)]


@func("RIGHT", "text, [count]", "text")
def _right(s, n=1):
    s, n = text(s), _count_arg(n)
    return s[-n:] if n else ""


@func("MID", "text, start, count", "text")
def _mid(s, start, n):
    start = int(number(start))
    if start < 1:
        raise VALUE
    return text(s)[start - 1:start - 1 + _count_arg(n)]


@func("CONCATENATE", "text, ...", "text")
def _concatenate(*a):
    return "".join(map(text, a))


@func("CONCAT", "text, ...", "text", refs=True)
def _concat(*a):
    return "".join(text(v) for v in _all(a))


@func("TEXTJOIN", "separator, skip_empty, text, ...", "text", refs=True)
def _textjoin(sep, skip, *a):
    parts = [text(v) for v in _all(a)]
    if boolean(_one(skip)):
        parts = [p for p in parts if p]
    return text(_one(sep)).join(parts)


@func("REPT", "text, times", "text")
def _rept(s, n):
    s, n = text(s), _count_arg(n)
    if len(s) * n > 32767:
        raise VALUE
    return s * n


def _start(n):
    n = int(number(n))
    if n < 1:
        raise VALUE
    return n - 1


@func("FIND", "what, text, [start]", "text")
def _find(what, s, start=1):
    i = text(s).find(text(what), _start(start))
    if i < 0:
        raise VALUE
    return i + 1


@func("SEARCH", "what, text, [start]", "text")
def _search(what, s, start=1):
    what, s, start = text(what), text(s), _start(start)
    rx = _wild(what)
    m = re.compile(rx.pattern[:-2] if rx else re.escape(what), re.I | re.S).search(s, start)
    if not m:
        raise VALUE
    return m.start() + 1


@func("SUBSTITUTE", "text, old, new, [which]", "text")
def _substitute(s, old, new, which=None):
    s, old, new = text(s), text(old), text(new)
    if not old:
        return s
    if which is None:
        return s.replace(old, new)
    parts, n = s.split(old), int(number(which))
    if n < 1:
        raise VALUE
    if n >= len(parts):
        return s
    return old.join(parts[:n]) + new + old.join(parts[n:])


@func("REPLACE", "text, start, count, new", "text")
def _replace(s, start, n, new):
    s, i = text(s), _start(start)
    return s[:i] + text(new) + s[i + _count_arg(n):]


@func("TEXT", "value, format", "text")
def _text(v, code):
    if isinstance(v, str):
        n = numfmt.parse_input(v)[0]
        v = v if isinstance(n, (str, bool)) or n is None else n
    return numfmt.show(0 if v is None else v, _local_code(text(code)))[0]


def _local_code(code):
    """In Russian Excel a year is written as "ГГГГ" and a decimal point as a comma."""
    out = code
    for a, b in (("Д", "d"), ("М", "m"), ("Г", "y"), ("ч", "h"), ("с", "s"), ("д", "d"), ("м", "m"), ("г", "y")):
        if a in out:
            out = out.replace(a, b)
    if numfmt.decimal_mark() == "," and "." not in out:
        out = re.sub(r"(?<=[0#]),(?=[0#]+$)", ".", out) if not re.search(r"#,##0$", out) else out
        out = out.replace("# ##0", "#,##0").replace("#\u00a0##0", "#,##0")
    return out


@func("VALUE", "text", "text")
def _value(s):
    return number(s)


@func("NUMBERVALUE", "text, [decimal], [group]", "text")
def _numbervalue(s, dec=".", group=","):
    s = text(s).replace(" ", "")
    s = s.replace(text(group), "") if text(group) else s
    try:
        return finite(float(s.replace(text(dec), ".")))
    except ValueError:
        raise VALUE


@func("FIXED", "number, [digits], [no_groups]", "text")
def _fixed(x, digits=2, plain=False):
    d = int(number(digits))
    return numfmt.show(_round(x, d, "half"), ("0" if boolean(plain) else "#,##0") + ("." + "0" * d if d > 0 else ""))[0]


@func("DOLLAR", "number, [digits]", "text")
def _dollar(x, digits=2):
    return numfmt.show(_round(x, digits, "half"), numfmt.currency_code(digits=max(0, int(number(digits)))))[0]


@func("CHAR UNICHAR", "code", "text")
def _char(n):
    n = int(number(n))
    if not 0 < n < 0x110000 or 0xd800 <= n < 0xe000:
        raise VALUE
    return chr(n)


@func("CODE UNICODE", "text", "text")
def _code(s):
    return ord(text(s)[0]) if text(s) else _bad()


def _bad():
    raise VALUE


func("EXACT", "text1, text2", "text")(lambda a, b: text(a) == text(b))


# ---------------------------------------------------------------- dates
def _date(v):
    """A datetime from a number or a text."""
    try:
        return numfmt.from_serial(number(v))
    except ValueError:
        raise NUM


def _day(v):
    return _date(v).date()


func("TODAY", "", "date")(lambda: numfmt.to_serial(datetime.date.today()))
func("NOW", "", "date")(lambda: numfmt.to_serial(datetime.datetime.now()))
func("YEAR", "date", "date")(lambda d: _date(d).year)
func("MONTH", "date", "date")(lambda d: _date(d).month)
func("DAY", "date", "date")(lambda d: _date(d).day)
func("HOUR", "time", "date")(lambda d: _date(d).hour)
func("MINUTE", "time", "date")(lambda d: _date(d).minute)
func("SECOND", "time", "date")(lambda d: _date(d).second)
func("ISOWEEKNUM", "date", "date")(lambda d: _date(d).isocalendar()[1])


@func("DATE", "year, month, day", "date")
def _mkdate(y, m, d):
    y, m, d = int(number(y)), int(number(m)), int(number(d))
    if 0 <= y < 1900:
        y += 1900
    y, m = y + (m - 1) // 12, (m - 1) % 12 + 1
    if not 1900 <= y <= 9999:
        raise NUM
    n = numfmt.to_serial(datetime.date(y, m, 1)) + d - 1
    if not 0 <= n < numfmt.MAX_SERIAL:
        raise NUM
    return n


@func("TIME", "hour, minute, second", "date")
def _mktime(h, m, s):
    return (int(number(h)) * 3600 + int(number(m)) * 60 + int(number(s))) / 86400 % 1


func("DATEVALUE", "text", "date")(lambda s: math.floor(number(s)))
func("TIMEVALUE", "text", "date")(lambda s: number(s) % 1)
func("DAYS", "end, start", "date")(lambda a, b: math.floor(number(a)) - math.floor(number(b)))


@func("WEEKDAY", "date, [type]", "date")
def _weekday(d, kind=1):
    w, kind = _date(d).weekday(), int(number(kind))         # Monday is 0
    if kind == 1:
        return (w + 1) % 7 + 1
    if kind == 2:
        return w + 1
    if kind == 3:
        return w
    if 11 <= kind <= 17:
        return (w - (kind - 11)) % 7 + 1
    raise NUM


@func("WEEKNUM", "date, [type]", "date")
def _weeknum(d, kind=1):
    d, kind = _day(d), int(number(kind))
    if kind == 21:
        return d.isocalendar()[1]
    first = 6 if kind in (1, 17) else 0 if kind == 2 else (kind - 11) % 7
    jan = datetime.date(d.year, 1, 1)
    return ((d - jan).days + (jan.weekday() - first) % 7) // 7 + 1


def _months(d, n):
    d = _day(d)
    m = d.year * 12 + d.month - 1 + int(number(n))
    y, m = divmod(m, 12)
    if not 1900 <= y <= 9999:
        raise NUM
    return y, m + 1, d.day


@func("EDATE", "date, months", "date")
def _edate(d, n):
    y, m, day = _months(d, n)
    return numfmt.to_serial(datetime.date(y, m, min(day, calendar.monthrange(y, m)[1])))


@func("EOMONTH", "date, months", "date")
def _eomonth(d, n):
    y, m, _d = _months(d, n)
    return numfmt.to_serial(datetime.date(y, m, calendar.monthrange(y, m)[1]))


@func("DATEDIF", "start, end, unit", "date")
def _datedif(a, b, unit):
    a, b, unit = _day(a), _day(b), text(unit).upper()
    if a > b:
        raise NUM
    months = (b.year - a.year) * 12 + b.month - a.month - (b.day < a.day)
    if unit == "D":
        return (b - a).days
    if unit == "M":
        return months
    if unit == "Y":
        return months // 12
    if unit == "YM":
        return months % 12
    if unit == "MD":
        return b.day - a.day if b.day >= a.day else \
            (b - (b.replace(day=1) - datetime.timedelta(1)).replace(
                day=min(a.day, (b.replace(day=1) - datetime.timedelta(1)).day))).days
    if unit == "YD":
        try:
            start = a.replace(year=b.year)
        except ValueError:
            start = datetime.date(b.year, 3, 1)
        if start > b:
            start = datetime.date(b.year - 1, start.month, min(start.day, 28 if start.month == 2 else start.day))
        return (b - start).days
    raise NUM


@func("DAYS360", "start, end, [european]", "date")
def _days360(a, b, european=False):
    a, b = _day(a), _day(b)
    if number(european):
        return (b.year - a.year) * 360 + (b.month - a.month) * 30 + min(b.day, 30) - min(a.day, 30)
    d1 = min(a.day, 30)
    d2 = 30 if b.day == 31 and d1 == 30 else b.day
    return (b.year - a.year) * 360 + (b.month - a.month) * 30 + d2 - d1


@func("YEARFRAC", "start, end, [basis]", "date")
def _yearfrac(a, b, basis=0):
    basis = int(number(basis))
    if number(a) > number(b):
        a, b = b, a
    n = (_day(b) - _day(a)).days
    if basis == 0 or basis == 4:
        return _days360(a, b) / 360
    if basis == 1:
        y1, y2 = _day(a).year, _day(b).year
        return n / (sum(366 if calendar.isleap(y) else 365 for y in range(y1, y2 + 1)) / (y2 - y1 + 1))
    return n / (360 if basis == 2 else 365)


def _holidays(a):
    return set() if a is None else {math.floor(n) for n in _nums([a])}


@func("NETWORKDAYS", "start, end, [holidays]", "date", refs=True)
def _networkdays(a, b, free=None):
    a, b, free = _int(a), _int(b), _holidays(free)
    sign = 1 if a <= b else -1
    a, b = min(a, b), max(a, b)
    weeks, rest = divmod(b - a + 1, 7)
    n = weeks * 5 + sum(1 for i in range(rest) if (a + i) % 7 > 1)      # serial % 7: 0 Saturday, 1 Sunday
    return sign * (n - sum(1 for d in free if a <= d <= b and d % 7 > 1))


@func("WORKDAY", "start, days, [holidays]", "date", refs=True)
def _workday(a, n, free=None):
    d, n, free = _int(a), int(_num(n)), _holidays(free)
    step = 1 if n >= 0 else -1
    if abs(n) > 1000000:
        raise NUM
    while n:
        d += step
        if d % 7 > 1 and d not in free:
            n -= step
    return d


# ---------------------------------------------------------------- looking up
@func("ROW", "[cell]", "lookup", lazy=True)
def _row(eng, sheet, node=None):
    if node is None:
        return eng.where[-1][1] + 1 if eng.where else 1
    a = eng.ref(node, sheet)
    if not isinstance(a, Area):
        raise VALUE
    return a.r1 + 1 if a.height == 1 else Arr([[r + 1] for r in range(a.r1, min(a.r2, a.r1 + 99999) + 1)])


@func("COLUMN", "[cell]", "lookup", lazy=True)
def _column(eng, sheet, node=None):
    if node is None:
        return eng.where[-1][2] + 1 if eng.where else 1
    a = eng.ref(node, sheet)
    if not isinstance(a, Area):
        raise VALUE
    return a.c1 + 1 if a.width == 1 else Arr([[c + 1 for c in range(a.c1, a.c2 + 1)]])


func("ROWS", "range", "lookup", refs=True)(lambda a: _table(a).height)
func("COLUMNS", "range", "lookup", refs=True)(lambda a: _table(a).width)


@func("ADDRESS", "row, column, [type], [a1], [sheet]", "lookup")
def _address(r, c, kind=1, _a1=True, sheet=None):
    r, c, kind = int(number(r)), int(number(c)), int(number(kind))
    if r < 1 or c < 1 or kind not in (1, 2, 3, 4):
        raise VALUE
    s = "%s%s%s%d" % ("$" if kind in (1, 3) else "", col_name(c - 1), "$" if kind in (1, 2) else "", r)
    return s if sheet is None else quote_sheet(text(sheet)) + "!" + s


@func("CHOOSE", "index, value, ...", "lookup", lazy=True)
def _choose(eng, sheet, i, *vals):
    i = int(number(_arg(eng, sheet, i)))
    if not 1 <= i <= len(vals):
        raise VALUE
    return eng.ref(vals[i - 1], sheet) if vals[i - 1] else 0


def _find_value(what, vals, approx):
    """Index of a value, or None. approx: sorted values, the last one that is not greater."""
    if isinstance(what, XlError):
        raise what
    if not approx:
        rx = _wild(what) if isinstance(what, str) else None
        for i, v in enumerate(vals):
            if v is None or isinstance(v, XlError):
                continue
            if rx.match(v) if rx and isinstance(v, str) else _same_kind(v, what) and compare(v, what) == 0:
                return i
        return None
    lo, hi, best = 0, len(vals) - 1, None
    while lo <= hi:
        mid = (lo + hi) // 2
        j = mid
        while j <= hi and not _same_kind(vals[j], what):     # skip cells of another type
            j += 1
        if j > hi:
            hi = mid - 1
        elif compare(vals[j], what) <= 0:
            best, lo = j, j + 1
        else:
            hi = mid - 1
    return best


def _same_kind(a, b):
    def kind(v):
        return 0 if type(v) in (int, float) else 1 if isinstance(v, str) else 2 if isinstance(v, bool) else 3
    return a is not None and kind(a) == kind(0 if b is None else b)


def _get(a, i, j):
    if not (0 <= i < a.height and 0 <= j < a.width):
        raise REF
    v = a.at(i, j) if isinstance(a, Area) else a.rows[i][j]
    return _raise(v)


def _line_of(table, across=False):
    """The first column or row. Only it is calculated: the rest of the table may need this very cell."""
    if isinstance(table, Area):
        r1, c1, r2, c2 = table.used()
        return [table.at(0, j) for j in range(c2 - c1 + 1)] if across else [table.at(i, 0) for i in range(r2 - r1 + 1)]
    return table.rows[0] if across else [r[0] for r in table.rows]


@func("VLOOKUP", "value, table, column, [approximate]", "lookup", refs=True)
def _vlookup(what, table, col, approx=True):
    table, col = _table(table), _int(col)
    if col < 1:
        raise VALUE
    if col > table.width:
        raise REF
    i = _find_value(_one(what), _line_of(table), boolean(_one(approx)) if approx is not None else False)
    if i is None:
        raise NA
    return _get(table, i, col - 1)


@func("HLOOKUP", "value, table, row, [approximate]", "lookup", refs=True)
def _hlookup(what, table, row, approx=True):
    table, row = _table(table), _int(row)
    if row < 1:
        raise VALUE
    if row > table.height:
        raise REF
    i = _find_value(_one(what), _line_of(table, True), boolean(_one(approx)) if approx is not None else False)
    if i is None:
        raise NA
    return _get(table, row - 1, i)


def _vector(a):
    a = _table(a)
    if a.width > 1 and a.height > 1:
        raise NA
    return [r[0] for r in a.rows] if a.width == 1 else list(a.rows[0])


def _vector_get(a, i):
    a = _table(a)
    return _get(a, i, 0) if a.width == 1 else _get(a, 0, i)


@func("LOOKUP", "value, range, [result_range]", "lookup", refs=True)
def _lookup(what, a, res=None):
    a = _table(a)
    if res is None and a.width > 1 and a.height > 1:
        vals = a.rows[0] if a.width > a.height else [r[0] for r in a.rows]
        i = _find_value(_one(what), vals, True)
        if i is None:
            raise NA
        return _get(a, a.height - 1, i) if a.width > a.height else _get(a, i, a.width - 1)
    i = _find_value(_one(what), _vector(a), True)
    if i is None:
        raise NA
    return _vector_get(a if res is None else res, i)


@func("MATCH", "value, range, [type]", "lookup", refs=True)
def _match(what, a, kind=1):
    vals, kind = _vector(a), _num(kind, 0)
    what = _one(what)
    if kind >= 0:
        i = _find_value(what, vals, kind > 0)
    else:
        i = None
        for j, v in enumerate(vals):
            if _same_kind(v, what):
                if compare(v, what) < 0:
                    break
                i = j
    if i is None:
        raise NA
    return i + 1


@func("XLOOKUP", "value, range, result_range, [if_not_found], [match], [search]", "lookup", refs=True)
def _xlookup(what, a, res, other=None, mode=0, search=1):
    i = _xfind(_one(what), _vector(a), int(_num(mode, 0)), int(_num(search, 1)))
    if i is None:
        if other is None:
            raise NA
        return _one(other)
    res = _table(res)
    a = _table(a)
    if a.width == 1 and res.width > 1:
        return Arr([res.rows[i]])
    return _vector_get(res, i)


def _xfind(what, vals, mode, search):
    order = range(len(vals) - 1, -1, -1) if search < 0 else range(len(vals))
    rx = _wild(what) if mode == 2 and isinstance(what, str) else None
    best = None
    for i in order:
        v = vals[i]
        if v is None and what is not None or isinstance(v, XlError):
            continue
        if rx:
            if isinstance(v, str) and rx.match(v):
                return i
            continue
        if not _same_kind(v, what):
            continue
        r = compare(v, what)
        if r == 0:
            return i
        if mode == -1 and r < 0 and (best is None or compare(v, vals[best]) > 0) or \
                mode == 1 and r > 0 and (best is None or compare(v, vals[best]) < 0):
            best = i
    return best


@func("XMATCH", "value, range, [match], [search]", "lookup", refs=True)
def _xmatch(what, a, mode=0, search=1):
    i = _xfind(_one(what), _vector(a), int(_num(mode, 0)), int(_num(search, 1)))
    if i is None:
        raise NA
    return i + 1


@func("INDEX", "range, row, [column], [area]", "lookup", refs=True)
def _index(a, r, c=None, area=1):
    if _int(area, 1) != 1:
        raise REF
    a, r = _table(a), int(_num(r, 0))
    if c is None:
        if a.height == 1 and a.width > 1:
            r, c = 1, r
        else:
            c = 0 if a.width > 1 else 1
    c = int(_num(c, 0))
    if r < 0 or c < 0:
        raise VALUE
    if r > a.height or c > a.width:
        raise REF
    if isinstance(a, Area):
        return Area(a.engine, a.sheet, a.r1 + r - 1 if r else a.r1, a.c1 + c - 1 if c else a.c1,
                    a.r1 + r - 1 if r else a.r2, a.c1 + c - 1 if c else a.c2)
    rows = [a.rows[r - 1]] if r else a.rows
    return Arr([[row[c - 1]] if c else row for row in rows])


@func("OFFSET", "cell, rows, columns, [height], [width]", "lookup", refs=True)
def _offset(a, dr, dc, h=None, w=None):
    if not isinstance(a, Area):
        raise VALUE
    r, c = a.r1 + int(_num(dr)), a.c1 + int(_num(dc))
    h = a.height if h is None else int(_num(h))
    w = a.width if w is None else int(_num(w))
    if r < 0 or c < 0 or h < 1 or w < 1:
        raise REF
    return Area(a.engine, a.sheet, r, c, r + h - 1, c + w - 1)


@func("INDIRECT", "text, [a1_style]", "lookup", lazy=True)
def _indirect(eng, sheet, node, style=None):
    from .formula import parse
    s = text(_one(_arg(eng, sheet, node)))
    if style is not None and not _num(_arg(eng, sheet, style), 0):
        head, _x, ref = s.rpartition("!")
        r0, c0 = eng.where[-1][1:]

        def place(p):
            m = re.match(r"R(?:(\d+)|\[(-?\d+)\])?C(?:(\d+)|\[(-?\d+)\])?$", p.strip(), re.I)
            if not m:
                raise REF
            r = int(m.group(1)) - 1 if m.group(1) else r0 + int(m.group(2) or 0)
            c = int(m.group(3)) - 1 if m.group(3) else c0 + int(m.group(4) or 0)
            if r < 0 or c < 0:
                raise REF
            return cell_name(r, c)
        s = (head + "!" if head else "") + ":".join(place(p) for p in ref.split(":"))
    try:
        tree = parse(s)
    except FormulaError:
        raise REF
    if tree[0] not in ("cell", "range", "name"):
        raise REF
    return eng.ref(tree, sheet)


@func("TRANSPOSE", "range", "lookup", refs=True)
def _transpose(a):
    return Arr([list(r) for r in zip(*_table(a).rows)])


@func("HYPERLINK", "address, [name]", "lookup")
def _hyperlink(url, name=None):
    return text(url) if name is None else name


# ---------------------------------------------------------------- information
def _info(names, test):
    @func(names, "value", "info", lazy=True)
    def run(eng, sheet, node):
        try:
            v = _arg(eng, sheet, node)
            v = v.first() if isinstance(v, Arr) else v
        except XlError as e:
            v = e
        return test(v)


_info("ISBLANK", lambda v: v is None)
_info("ISNUMBER", lambda v: type(v) in (int, float))
_info("ISTEXT", lambda v: isinstance(v, str))
_info("ISNONTEXT", lambda v: not isinstance(v, str))
_info("ISLOGICAL", lambda v: isinstance(v, bool))
_info("ISERROR", lambda v: isinstance(v, XlError))
_info("ISERR", lambda v: isinstance(v, XlError) and v != NA)
_info("ISNA", lambda v: v == NA)
_info("TYPE", lambda v: 16 if isinstance(v, XlError) else 4 if isinstance(v, bool) else 2 if isinstance(v, str) else 1)
func("ISEVEN", "number", "info")(lambda x: int(number(x)) % 2 == 0)
func("ISODD", "number", "info")(lambda x: int(number(x)) % 2 == 1)
func("N", "value", "info")(lambda v: 0 if isinstance(v, str) else number(v))


@func("NA", "", "info")
def _na():
    raise NA


@func("ISFORMULA", "cell", "info", refs=True)
def _isformula(a):
    return _source(a) is not None


@func("FORMULATEXT", "cell", "info", refs=True)
def _formulatext(a):
    s = _source(a)
    if s is None:
        raise NA
    return s


def _source(a):
    if not isinstance(a, Area):
        raise VALUE
    cell = a.sheet.cells.get((a.r1, a.c1))
    return cell.v if cell is not None and isinstance(cell.v, str) and cell.v.startswith("=") and not cell.text else None


@func("CELL", "what, cell", "info", refs=True)
def _cell(what, a):
    what = text(_one(what)).lower()
    if not isinstance(a, Area):
        raise VALUE
    known = {"address": lambda: "$%s$%d" % (col_name(a.c1), a.r1 + 1), "row": lambda: a.r1 + 1,
             "col": lambda: a.c1 + 1, "contents": lambda: _raise(a.first()),
             "type": lambda: "b" if a.first() is None else "l" if isinstance(a.first(), str) else "v"}
    what = {"adresse": "address", "адрес": "address", "ligne": "row", "строка": "row", "colonne": "col", "столбец": "col",
            "contenu": "contents", "содержимое": "contents", "тип": "type"}.get(what, what)
    if what not in known:
        raise VALUE
    return known[what]()


# ---------------------------------------------------------------- money
def _annuity(rate, n, kind):
    """((1+rate)^n, what one payment of 1 is worth at the end)"""
    if rate == 0:
        return 1.0, n
    q = (1 + rate) ** n
    return q, (1 + rate * kind) * (q - 1) / rate


@func("PMT", "rate, periods, present, [future], [type]", "money")
def _pmt(rate, n, pv, fv=0, kind=0):
    q, s = _annuity(number(rate), number(n), number(kind))
    return finite(-(number(pv) * q + number(fv)) / s) if s else _bad_num()


def _bad_num():
    raise NUM


@func("FV", "rate, periods, payment, [present], [type]", "money")
def _fv(rate, n, pmt, pv=0, kind=0):
    q, s = _annuity(number(rate), number(n), number(kind))
    return finite(-(number(pv) * q + number(pmt) * s))


@func("PV", "rate, periods, payment, [future], [type]", "money")
def _pv(rate, n, pmt, fv=0, kind=0):
    q, s = _annuity(number(rate), number(n), number(kind))
    return finite(-(number(fv) + number(pmt) * s) / q)


@func("NPER", "rate, payment, present, [future], [type]", "money")
def _nper(rate, pmt, pv, fv=0, kind=0):
    rate, pmt, pv, fv, kind = map(number, (rate, pmt, pv, fv, kind))
    if rate == 0:
        return -(pv + fv) / pmt if pmt else _bad_num()
    a = pmt * (1 + rate * kind) / rate
    if pv + a == 0 or (a - fv) / (pv + a) <= 0:
        raise NUM
    return math.log((a - fv) / (pv + a)) / math.log(1 + rate)


def _interest(rate, per, n, pv, fv, kind):
    rate, per, n, pv, fv, kind = map(number, (rate, per, n, pv, fv, kind))
    if not 1 <= per <= n:
        raise NUM
    pay = _pmt(rate, n, pv, fv, kind)
    if per == 1 and kind:
        return 0, pay
    left = _fv(rate, per - 1, pay, pv, kind)
    i = left * rate
    return (i / (1 + rate) if kind else i), pay


@func("IPMT", "rate, period, periods, present, [future], [type]", "money")
def _ipmt(rate, per, n, pv, fv=0, kind=0):
    return finite(_interest(rate, per, n, pv, fv, kind)[0])


@func("PPMT", "rate, period, periods, present, [future], [type]", "money")
def _ppmt(rate, per, n, pv, fv=0, kind=0):
    i, pay = _interest(rate, per, n, pv, fv, kind)
    return finite(pay - i)


def solve(f, guess=0.1, low=-0.999999, high=1e6):
    """A root of f near the guess: Newton first, then halving. NUM if there is none."""
    x = guess
    for _i in range(60):
        try:
            y = f(x)
            d = (f(x + 1e-7) - f(x - 1e-7)) / 2e-7
            if abs(y) < 1e-11:
                return x
            step = y / d
        except (ZeroDivisionError, OverflowError, XlError, ValueError):
            break
        x -= step
        if x <= low or x != x:
            break
        if abs(step) < 1e-12 * max(1, abs(x)):
            return x
    points = [low + 0.0001, -0.9, -0.5, -0.1, 0.0001, 0.05, 0.2, 0.5, 1, 3, 10, 100, 1000, high]
    prev = None
    for p in points:
        try:
            y = f(p)
        except (ZeroDivisionError, OverflowError, XlError, ValueError):
            prev = None
            continue
        if prev is not None and prev[1] * y <= 0:
            a, ya, b = prev[0], prev[1], p
            for _i in range(200):
                m = (a + b) / 2
                ym = f(m)
                if ya * ym <= 0:
                    b = m
                else:
                    a, ya = m, ym
            return (a + b) / 2
        prev = p, y
    raise NUM


@func("RATE", "periods, payment, present, [future], [type], [guess]", "money")
def _rate(n, pmt, pv, fv=0, kind=0, guess=0.1):
    n, pmt, pv, fv, kind = map(number, (n, pmt, pv, fv, kind))

    def f(rate):
        q, s = _annuity(rate, n, kind)
        return pv * q + pmt * s + fv
    scale = max(abs(pv), abs(fv), abs(pmt), 1)
    return solve(lambda x: f(x) / scale, number(guess))


@func("NPV", "rate, value, ...", "money", refs=True)
def _npv(rate, *a):
    rate = _num(rate)
    if rate == -1:
        raise DIV0
    return finite(math.fsum(v / (1 + rate) ** (i + 1) for i, v in enumerate(_nums(a))))


@func("IRR", "values, [guess]", "money", refs=True)
def _irr(a, guess=0.1):
    v = _nums([a])
    if not v or min(v) >= 0 or max(v) <= 0:
        raise NUM
    scale = max(map(abs, v))
    return solve(lambda r: math.fsum(x / scale / (1 + r) ** i for i, x in enumerate(v)), _num(guess, 0.1))


@func("XNPV", "rate, values, dates", "money", refs=True)
def _xnpv(rate, vals, days):
    v, d, rate = _nums([vals]), _nums([days]), _num(rate)
    if len(v) != len(d) or not v:
        raise NUM
    return finite(math.fsum(x / (1 + rate) ** ((t - d[0]) / 365) for x, t in zip(v, d)))


@func("XIRR", "values, dates, [guess]", "money", refs=True)
def _xirr(vals, days, guess=0.1):
    v, d = _nums([vals]), _nums([days])
    if len(v) != len(d) or not v or min(v) >= 0 or max(v) <= 0:
        raise NUM
    scale = max(map(abs, v))
    return solve(lambda r: math.fsum(x / scale / (1 + r) ** ((t - d[0]) / 365) for x, t in zip(v, d)), _num(guess, 0.1))


func("SLN", "cost, salvage, life", "money")(
    lambda c, s, n: (number(c) - number(s)) / number(n) if number(n) else _div0())


@func("SYD", "cost, salvage, life, period", "money")
def _syd(c, s, n, per):
    n, per = number(n), number(per)
    if not 1 <= per <= n:
        raise NUM
    return (number(c) - number(s)) * (n - per + 1) * 2 / (n * (n + 1))


@func("DDB", "cost, salvage, life, period, [factor]", "money")
def _ddb(c, s, n, per, factor=2):
    c, s, n, per, factor = map(number, (c, s, n, per, factor))
    if n <= 0 or not 1 <= per <= n or per > 100000:
        raise NUM
    left = c
    for _i in range(int(per)):
        part = min(left * factor / n, max(0, left - s))
        left -= part
    return part


func("EFFECT", "rate, periods", "money")(
    lambda r, n: (1 + number(r) / int(number(n))) ** int(number(n)) - 1 if number(n) >= 1 else _bad_num())
func("NOMINAL", "rate, periods", "money")(
    lambda r, n: ((1 + number(r)) ** (1 / int(number(n))) - 1) * int(number(n)) if number(n) >= 1 else _bad_num())


# ---------------------------------------------------------------- names in other languages
_RU = """SUM СУММ|PRODUCT ПРОИЗВЕД|SUMPRODUCT СУММПРОИЗВ|SUMSQ СУММКВ|SQRT КОРЕНЬ|PI ПИ|SIGN ЗНАК|INT ЦЕЛОЕ|DEGREES ГРАДУСЫ
RADIANS РАДИАНЫ|POWER СТЕПЕНЬ|ROUND ОКРУГЛ|ROUNDUP ОКРУГЛВВЕРХ|ROUNDDOWN ОКРУГЛВНИЗ|TRUNC ОТБР|MROUND ОКРУГЛТ
CEILING ОКРВВЕРХ|FLOOR ОКРВНИЗ|MOD ОСТАТ|QUOTIENT ЧАСТНОЕ|EVEN ЧЁТН|ODD НЕЧЁТ|GCD НОД|LCM НОК|FACT ФАКТР|COMBIN ЧИСЛКОМБ
PERMUT ПЕРЕСТ|RAND СЛЧИС|RANDBETWEEN СЛУЧМЕЖДУ|ROMAN РИМСКОЕ|ARABIC АРАБСКОЕ|BASE ОСНОВАНИЕ|DECIMAL ДЕС|DEC2BIN ДЕС.В.ДВ
DEC2HEX ДЕС.В.ШЕСТН|BIN2DEC ДВ.В.ДЕС|HEX2DEC ШЕСТН.В.ДЕС|SUBTOTAL ПРОМЕЖУТОЧНЫЕ.ИТОГИ|AVERAGE СРЗНАЧ|STDEV СТАНДОТКЛОН
STDEV.S СТАНДОТКЛОН.В|STDEVP СТАНДОТКЛОНП|STDEV.P СТАНДОТКЛОН.Г|VAR ДИСП|VAR.S ДИСП.В|VARP ДИСПР|VAR.P ДИСП.Г|AVEDEV СРОТКЛ
DEVSQ КВАДРОТКЛ|MEDIAN МЕДИАНА|MODE МОДА|MODE.SNGL МОДА.ОДН|GEOMEAN СРГЕОМ|HARMEAN СРГАРМ|MAX МАКС|MIN МИН|MAXA МАКСА|MINA МИНА
COUNTA СЧЁТЗ|AVERAGEA СРЗНАЧА|COUNT СЧЁТ|COUNTBLANK СЧИТАТЬПУСТОТЫ|LARGE НАИБОЛЬШИЙ|SMALL НАИМЕНЬШИЙ|RANK РАНГ|RANK.EQ РАНГ.РВ
PERCENTILE ПЕРСЕНТИЛЬ|PERCENTILE.INC ПРОЦЕНТИЛЬ.ВКЛ|QUARTILE КВАРТИЛЬ|QUARTILE.INC КВАРТИЛЬ.ВКЛ|CORREL КОРРЕЛ|SLOPE НАКЛОН
INTERCEPT ОТРЕЗОК|RSQ КВПИРСОН|FORECAST ПРЕДСКАЗ|COVAR КОВАР|NORMDIST НОРМРАСП|NORMINV НОРМОБР|NORMSDIST НОРМСТРАСП
NORMSINV НОРМСТОБР|STANDARDIZE НОРМАЛИЗАЦИЯ|SUMIF СУММЕСЛИ|SUMIFS СУММЕСЛИМН|COUNTIF СЧЁТЕСЛИ|COUNTIFS СЧЁТЕСЛИМН
AVERAGEIF СРЗНАЧЕСЛИ|AVERAGEIFS СРЗНАЧЕСЛИМН|MAXIFS МАКСЕСЛИ|MINIFS МИНЕСЛИ|IF ЕСЛИ|IFS ЕСЛИМН|SWITCH ПЕРЕКЛЮЧ|IFERROR ЕСЛИОШИБКА
IFNA ЕСНД|AND И|OR ИЛИ|XOR ИСКЛИЛИ|NOT НЕ|TRUE ИСТИНА|FALSE ЛОЖЬ|LEN ДЛСТР|LOWER СТРОЧН|UPPER ПРОПИСН|TRIM СЖПРОБЕЛЫ
CLEAN ПЕЧСИМВ|T Т|PROPER ПРОПНАЧ|LEFT ЛЕВСИМВ|RIGHT ПРАВСИМВ|MID ПСТР|CONCATENATE СЦЕПИТЬ|CONCAT СЦЕП|TEXTJOIN ОБЪЕДИНИТЬ
REPT ПОВТОР|FIND НАЙТИ|SEARCH ПОИСК|SUBSTITUTE ПОДСТАВИТЬ|REPLACE ЗАМЕНИТЬ|TEXT ТЕКСТ|VALUE ЗНАЧЕН|NUMBERVALUE ЧЗНАЧ
FIXED ФИКСИРОВАННЫЙ|DOLLAR РУБЛЬ|CHAR СИМВОЛ|UNICHAR ЮНИСИМВ|CODE КОДСИМВ|EXACT СОВПАД|TODAY СЕГОДНЯ|NOW ТДАТА|YEAR ГОД
MONTH МЕСЯЦ|DAY ДЕНЬ|HOUR ЧАС|MINUTE МИНУТЫ|SECOND СЕКУНДЫ|ISOWEEKNUM НОМНЕДЕЛИ.ISO|DATE ДАТА|TIME ВРЕМЯ|DATEVALUE ДАТАЗНАЧ
TIMEVALUE ВРЕМЗНАЧ|DAYS ДНИ|WEEKDAY ДЕНЬНЕД|WEEKNUM НОМНЕДЕЛИ|EDATE ДАТАМЕС|EOMONTH КОНМЕСЯЦА|DATEDIF РАЗНДАТ|DAYS360 ДНЕЙ360
YEARFRAC ДОЛЯГОДА|NETWORKDAYS ЧИСТРАБДНИ|WORKDAY РАБДЕНЬ|ROW СТРОКА|COLUMN СТОЛБЕЦ|ROWS ЧСТРОК|COLUMNS ЧИСЛСТОЛБ|ADDRESS АДРЕС
CHOOSE ВЫБОР|VLOOKUP ВПР|HLOOKUP ГПР|LOOKUP ПРОСМОТР|MATCH ПОИСКПОЗ|XLOOKUP ПРОСМОТРX|XMATCH ПОИСКПОЗX|INDEX ИНДЕКС|OFFSET СМЕЩ
INDIRECT ДВССЫЛ|TRANSPOSE ТРАНСП|HYPERLINK ГИПЕРССЫЛКА|ISBLANK ЕПУСТО|ISNUMBER ЕЧИСЛО|ISTEXT ЕТЕКСТ|ISNONTEXT ЕНЕТЕКСТ
ISLOGICAL ЕЛОГИЧ|ISERROR ЕОШИБКА|ISERR ЕОШ|ISNA ЕНД|TYPE ТИП|ISEVEN ЕЧЁТН|ISODD ЕНЕЧЁТ|N Ч|NA НД|ISFORMULA ЕФОРМУЛА
FORMULATEXT Ф.ТЕКСТ|CELL ЯЧЕЙКА|PMT ПЛТ|FV БС|PV ПС|NPER КПЕР|IPMT ПРПЛТ|PPMT ОСПЛТ|RATE СТАВКА|NPV ЧПС|IRR ВСД|XNPV ЧИСТНЗ
XIRR ЧИСТВНДОХ|SLN АПЛ|SYD АСЧ|DDB ДДОБ|EFFECT ЭФФЕКТ|NOMINAL НОМИНАЛ"""
_FR = """SUM SOMME|PRODUCT PRODUIT|SUMPRODUCT SOMMEPROD|SUMSQ SOMME.CARRES|SQRT RACINE|SIGN SIGNE|INT ENT|DEGREES DEGRES
POWER PUISSANCE|ROUND ARRONDI|ROUNDUP ARRONDI.SUP|ROUNDDOWN ARRONDI.INF|TRUNC TRONQUE|MROUND ARRONDI.AU.MULTIPLE
CEILING PLAFOND|FLOOR PLANCHER|EVEN PAIR|ODD IMPAIR|GCD PGCD|LCM PPCM|PERMUT PERMUTATION|RAND ALEA
RANDBETWEEN ALEA.ENTRE.BORNES|ROMAN ROMAIN|ARABIC CHIFFRE.ARABE|DEC2BIN DECBIN|DEC2HEX DECHEX|BIN2DEC BINDEC|HEX2DEC HEXDEC
SUBTOTAL SOUS.TOTAL|AVERAGE MOYENNE|STDEV ECARTYPE|STDEV.S ECARTYPE.STANDARD|STDEVP ECARTYPEP|STDEV.P ECARTYPE.PEARSON
VAR.P VAR.P.N|AVEDEV ECART.MOYEN|DEVSQ SOMME.CARRES.ECARTS|MEDIAN MEDIANE|GEOMEAN MOYENNE.GEOMETRIQUE
HARMEAN MOYENNE.HARMONIQUE|COUNTA NBVAL|AVERAGEA AVERAGEA|COUNT NB|COUNTBLANK NB.VIDE|LARGE GRANDE.VALEUR
SMALL PETITE.VALEUR|RANK RANG|RANK.EQ EQUATION.RANG|PERCENTILE CENTILE|CORREL COEFFICIENT.CORRELATION|SLOPE PENTE
INTERCEPT ORDONNEE.ORIGINE|RSQ COEFFICIENT.DETERMINATION|FORECAST PREVISION|COVAR COVARIANCE|NORMDIST LOI.NORMALE
NORMINV LOI.NORMALE.INVERSE|STANDARDIZE CENTREE.REDUITE|SUMIF SOMME.SI|SUMIFS SOMME.SI.ENS|COUNTIF NB.SI|COUNTIFS NB.SI.ENS
AVERAGEIF MOYENNE.SI|AVERAGEIFS MOYENNE.SI.ENS|MAXIFS MAX.SI.ENS|MINIFS MIN.SI.ENS|IF SI|IFS SI.CONDITIONS|SWITCH SI.MULTIPLE
IFERROR SIERREUR|IFNA SI.NON.DISP|AND ET|OR OU|XOR OUX|NOT NON|TRUE VRAI|FALSE FAUX|LEN NBCAR|LOWER MINUSCULE|UPPER MAJUSCULE
TRIM SUPPRESPACE|CLEAN EPURAGE|PROPER NOMPROPRE|LEFT GAUCHE|RIGHT DROITE|MID STXT|CONCATENATE CONCATENER|TEXTJOIN JOINDRE.TEXTE
FIND TROUVE|SEARCH CHERCHE|SUBSTITUTE SUBSTITUE|REPLACE REMPLACER|TEXT TEXTE|VALUE CNUM|NUMBERVALUE VALEURNOMBRE|FIXED CTXT
DOLLAR DEVISE|CHAR CAR|TODAY AUJOURDHUI|NOW MAINTENANT|YEAR ANNEE|MONTH MOIS|DAY JOUR|HOUR HEURE|SECOND SECONDE
ISOWEEKNUM NO.SEMAINE.ISO|TIME TEMPS|DATEVALUE DATEVAL|TIMEVALUE TEMPSVAL|DAYS JOURS|WEEKDAY JOURSEM|WEEKNUM NO.SEMAINE
EDATE MOIS.DECALER|EOMONTH FIN.MOIS|DAYS360 JOURS360|YEARFRAC FRACTION.ANNEE|NETWORKDAYS NB.JOURS.OUVRES
WORKDAY SERIE.JOUR.OUVRE|ROW LIGNE|COLUMN COLONNE|ROWS LIGNES|COLUMNS COLONNES|ADDRESS ADRESSE|CHOOSE CHOISIR
VLOOKUP RECHERCHEV|HLOOKUP RECHERCHEH|LOOKUP RECHERCHE|MATCH EQUIV|XLOOKUP RECHERCHEX|XMATCH EQUIVX|OFFSET DECALER
HYPERLINK LIEN_HYPERTEXTE|ISBLANK ESTVIDE|ISNUMBER ESTNUM|ISTEXT ESTTEXTE|ISNONTEXT ESTNONTEXTE|ISLOGICAL ESTLOGIQUE
ISERROR ESTERREUR|ISERR ESTERR|ISNA ESTNA|TYPE TYPE|ISEVEN EST.PAIR|ISODD EST.IMPAIR|ISFORMULA ESTFORMULE
FORMULATEXT FORMULETEXTE|CELL CELLULE|PMT VPM|FV VC|PV VA|NPER NPM|IPMT INTPER|PPMT PRINCPER|RATE TAUX|NPV VAN|IRR TRI
XNPV VAN.PAIEMENTS|XIRR TRI.PAIEMENTS|SLN AMORLIN|EFFECT TAUX.EFFECTIF|NOMINAL TAUX.NOMINAL"""


def _names(table):
    return dict(p.split(" ") for p in table.replace("\n", "|").split("|"))


from . import morefuncs  # noqa: E402  it adds to FUNCS

TO_LOCAL = {"ru": _names(_RU + "\n" + morefuncs.RU), "fr": _names(_FR + "\n" + morefuncs.FR), "en": {}}
FROM_LOCAL = {}
for _table_ in TO_LOCAL.values():           # names of any language are understood in every one
    for _en, _local in _table_.items():
        FROM_LOCAL.setdefault(_local, _en)
        FROM_LOCAL.setdefault(_local.replace("Ё", "Е"), _en)
for _en in FUNCS:                           # an English name always means itself
    FROM_LOCAL.pop(_en, None)

GROUPS = ["math", "stat", "logic", "text", "date", "lookup", "money", "info"]
__all__ = ["FUNCS", "GROUPS", "TO_LOCAL", "FROM_LOCAL", "NEW_IN_2010", "criterion", "solve", "cell_name", "parse_range"]
