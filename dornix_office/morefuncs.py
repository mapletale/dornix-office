"""The rarer functions of the spreadsheet: distributions, matrices, databases, bonds, complex numbers.
functions.py loads this file; the names and the answers are those of Excel."""

import cmath
import datetime
import math
import re
import statistics

from .formula import DIV0, NA, NUM, REF, VALUE, Area, Arr, XlError, finite, number, text
from .functions import (FUNCS, NEW_IN_2010, _all, _arg, _day, _days360, _int, _num, _nums, _nums_a, _one, _table, criterion, func, solve)

_ERROR_NUMBERS = {"#NULL!": 1, "#DIV/0!": 2, "#VALUE!": 3, "#REF!": 4, "#NAME?": 5, "#NUM!": 6, "#N/A": 7}


def _bad(error=NUM):
    raise error


def _need(ok, error=NUM):
    if not ok:
        raise error


def _new(names):
    NEW_IN_2010.update(names.split())


# ---------------------------------------------------------------- mathematics
func("ASINH", "number", "math")(lambda x: math.asinh(number(x)))
func("ACOSH", "number", "math")(lambda x: math.acosh(number(x)) if number(x) >= 1 else _bad())
func("ATANH", "number", "math")(lambda x: math.atanh(number(x)) if abs(number(x)) < 1 else _bad())
func("SQRTPI", "number", "math")(lambda x: math.sqrt(number(x) * math.pi) if number(x) >= 0 else _bad())
for _n, _f in (("SEC", lambda x: 1 / math.cos(x)), ("CSC", lambda x: 1 / math.sin(x)), ("COT", lambda x: 1 / math.tan(x)),
               ("SECH", lambda x: 1 / math.cosh(x)), ("CSCH", lambda x: 1 / math.sinh(x)), ("COTH", lambda x: 1 / math.tanh(x)),
               ("ACOT", lambda x: math.pi / 2 - math.atan(x)), ("ACOTH", lambda x: math.atanh(1 / x))):
    if _n not in FUNCS:
        func(_n, "number", "math")(lambda x, f=_f: f(number(x)))
        _new(_n)


@func("FACTDOUBLE", "number", "math")
def _factdouble(x):
    n = math.floor(number(x))
    _need(-1 <= n <= 300)
    out = 1
    while n > 1:
        out, n = out * n, n - 2
    return out


@func("MULTINOMIAL", "number, ...", "math", refs=True)
def _multinomial(*a):
    v = [math.floor(x) for x in _nums(a)]
    _need(all(x >= 0 for x in v))
    out = math.factorial(sum(v))
    for x in v:
        out //= math.factorial(x)
    return finite(out)


@func("SERIESSUM", "x, power, step, coefficients", "math", refs=True)
def _seriessum(x, n, m, a):
    x, n, m = _num(x), _num(n), _num(m)
    return finite(math.fsum(c * x ** (n + i * m) for i, c in enumerate(_nums([a]))))


def _pairs(a, b):
    a, b = _table(a), _table(b)
    _need((a.height, a.width) == (b.height, b.width), NA)
    out = []
    for x, y in zip(_every(a), _every(b)):
        for v in (x, y):
            if isinstance(v, XlError):
                raise v
        if type(x) in (int, float) and type(y) in (int, float):
            out.append((x, y))
    return out


def _every(a):
    """All values of a range with the empty ones, row after row."""
    return [a.at(i, j) for i in range(a.height) for j in range(a.width)] if isinstance(a, Area) else [v for r in a.rows for v in r]


func("SUMXMY2", "x, y", "math", refs=True)(lambda a, b: finite(math.fsum((x - y) ** 2 for x, y in _pairs(a, b))))
func("SUMX2MY2", "x, y", "math", refs=True)(lambda a, b: finite(math.fsum(x * x - y * y for x, y in _pairs(a, b))))
func("SUMX2PY2", "x, y", "math", refs=True)(lambda a, b: finite(math.fsum(x * x + y * y for x, y in _pairs(a, b))))


# matrices
def _matrix(a):
    a = _table(a)
    rows = [[a.at(i, j) for j in range(a.width)] for i in range(a.height)] if isinstance(a, Area) else a.rows
    for r in rows:
        for v in r:
            if isinstance(v, XlError):
                raise v
            _need(type(v) in (int, float), VALUE)
    return [list(r) for r in rows]


def _multiply(a, b):
    _need(len(a[0]) == len(b), VALUE)
    cols = list(zip(*b))
    return [[math.fsum(x * y for x, y in zip(r, c)) for c in cols] for r in a]


def _solve_rows(a, b):
    """Gauss: (x where a*x = b, the determinant). x is None if there is no single answer."""
    n = len(a)
    m = [list(map(float, r)) + list(map(float, s)) for r, s in zip(a, b)]
    det = 1.0
    size = max((abs(v) for r in a for v in r), default=1) or 1
    for i in range(n):
        p = max(range(i, n), key=lambda k: abs(m[k][i]))
        if abs(m[p][i]) <= 1e-14 * size:
            return None, 0
        if p != i:
            m[i], m[p] = m[p], m[i]
            det = -det
        det *= m[i][i]
        d = m[i][i]
        m[i] = [v / d for v in m[i]]
        for k in range(n):
            if k != i and m[k][i]:
                q = m[k][i]
                m[k] = [v - q * w for v, w in zip(m[k], m[i])]
    return [r[n:] for r in m], det


func("MMULT", "array, array", "math", refs=True)(lambda a, b: Arr(_multiply(_matrix(a), _matrix(b))))


@func("MDETERM", "array", "math", refs=True)
def _mdeterm(a):
    a = _matrix(a)
    _need(len(a) == len(a[0]), VALUE)
    return _solve_rows(a, [[] for _r in a])[1]


@func("MINVERSE", "array", "math", refs=True)
def _minverse(a):
    a = _matrix(a)
    n = len(a)
    _need(n == len(a[0]), VALUE)
    out = _solve_rows(a, [[float(i == j) for j in range(n)] for i in range(n)])[0]
    _need(out is not None)
    return Arr(out)


@func("MUNIT", "size", "math")
def _munit(n):
    n = int(number(n))
    _need(0 < n <= 1000, VALUE)
    return Arr([[int(i == j) for j in range(n)] for i in range(n)])


# ---------------------------------------------------------------- bases
def _digits(x, radix, size):
    """A number out of text of a two's complement of `size` digits."""
    s = text(x).strip().upper()
    if not s:
        return 0
    _need(len(s) <= size)
    try:
        v = int(s, radix)
    except ValueError:
        raise NUM
    return v - radix ** size if v >= radix ** size // 2 else v


def _show_digits(v, radix, size, places=None):
    v = int(v)
    half = radix ** size // 2
    if radix == 2:
        half = 512
    _need(-half <= v < half)
    if v < 0:
        v += 2 * half
        places = None
    s = ""
    while v or not s:
        s, v = "0123456789ABCDEF"[v % radix] + s, v // radix
    if places is not None:
        n = int(number(places))
        _need(len(s) <= n <= 10)
        s = s.zfill(n)
    return s


_BASES = {"BIN": 2, "OCT": 8, "HEX": 16}
for _a, _ra in _BASES.items():
    func("DEC2" + _a, "number, [places]", "math")(
        lambda x, p=None, r=_ra: _show_digits(math.floor(number(x)) if number(x) >= 0 else math.ceil(number(x)), r, 10, p))
    func(_a + "2DEC", "text", "math")(lambda x, r=_ra: _digits(x, r, 10))
    for _b, _rb in _BASES.items():
        if _a != _b:
            func("%s2%s" % (_a, _b), "text, [places]", "math")(
                lambda x, p=None, r=_ra, q=_rb: _show_digits(_digits(x, r, 10), q, 10, p))


# ---------------------------------------------------------------- distributions
def _lbeta(a, b):
    return math.lgamma(a) + math.lgamma(b) - math.lgamma(a + b)


def _beta_part(x, a, b):
    """The regularized incomplete beta function."""
    if x <= 0:
        return 0.0
    if x >= 1:
        return 1.0
    if x > (a + 1) / (a + b + 2):
        return 1 - _beta_part(1 - x, b, a)
    front = math.exp(a * math.log(x) + b * math.log1p(-x) - _lbeta(a, b)) / a
    tiny = 1e-300
    f, c, d = 1.0, 1.0, 0.0
    for i in range(2000):
        m = i // 2
        if i == 0:
            t = 1.0
        elif i % 2 == 0:
            t = m * (b - m) * x / ((a + 2 * m - 1) * (a + 2 * m))
        else:
            t = -(a + m) * (a + b + m) * x / ((a + 2 * m) * (a + 2 * m + 1))
        d = 1 + t * d
        d = 1 / (d if abs(d) > tiny else tiny)
        c = 1 + t / c
        c = c if abs(c) > tiny else tiny
        f *= c * d
        if abs(1 - c * d) < 1e-15:
            break
    return front * (f - 1)


def _gamma_part(a, x):
    """The regularized lower incomplete gamma function."""
    if x <= 0:
        return 0.0
    front = math.exp(-x + a * math.log(x) - math.lgamma(a))
    if x < a + 1:
        term = total = 1 / a
        n = a
        for _i in range(10000):
            n += 1
            term *= x / n
            total += term
            if term < total * 1e-16:
                break
        return total * front
    return 1 - _gamma_tail(a, x, front)


def _gamma_tail(a, x, front):
    b = x + 1 - a
    c, d = 1e300, 1 / b
    h = d
    for i in range(1, 10000):
        t = -i * (i - a)
        b += 2
        d = 1 / (t * d + b or 1e-300)
        c = b + t / c or 1e-300
        h *= c * d
        if abs(c * d - 1) < 1e-16:
            break
    return h * front


def _gamma_upper(a, x):
    if x <= 0:
        return 1.0
    if x < a + 1:
        return 1 - _gamma_part(a, x)
    return _gamma_tail(a, x, math.exp(-x + a * math.log(x) - math.lgamma(a)))


def _inverse(cdf, p, low, high):
    """x where the growing cdf(x) = p."""
    if high is None:
        high = max(1.0, low + 1)
        while cdf(high) < p:
            high = high * 2 + 1
            _need(high < 1e300)
    if low is None:
        low = -1.0
        while cdf(low) > p:
            low *= 2
            _need(low > -1e300)
    for _i in range(400):
        m = (low + high) / 2
        if m in (low, high):
            break
        if cdf(m) < p:
            low = m
        else:
            high = m
    return (low + high) / 2


def _phi(z):
    return math.erfc(-z / math.sqrt(2)) / 2


def _phi_inverse(p):
    _need(0 < p < 1)
    return statistics.NormalDist().inv_cdf(p)


def _t_tail(x, n):
    """P(T > x) for x >= 0"""
    return _beta_part(n / (n + x * x), n / 2, 0.5) / 2


def _flag(v):
    return bool(number(v))


@func("BINOMDIST BINOM.DIST", "successes, trials, probability, cumulative", "stat")
def _binomdist(k, n, p, cum):
    k, n, p = math.floor(number(k)), math.floor(number(n)), number(p)
    _need(0 <= k <= n and 0 <= p <= 1)

    def one(i):
        if p in (0, 1):
            return float(i == n * p)
        return math.exp(math.lgamma(n + 1) - math.lgamma(i + 1) - math.lgamma(n - i + 1) + i * math.log(p) + (n - i) * math.log1p(-p))
    return min(1.0, math.fsum(one(i) for i in range(k + 1))) if _flag(cum) else one(k)


@func("CRITBINOM BINOM.INV", "trials, probability, criterion", "stat")
def _critbinom(n, p, alpha):
    n, p, alpha = math.floor(number(n)), number(p), number(alpha)
    _need(n >= 0 and 0 <= p <= 1 and 0 <= alpha <= 1)
    total = 0
    for k in range(n + 1):
        total += _binomdist(k, n, p, False)
        if total >= alpha - 1e-15:
            return k
    return n


@func("NEGBINOMDIST", "failures, successes, probability", "stat")
def _negbinomdist(f, s, p):
    f, s, p = math.floor(number(f)), math.floor(number(s)), number(p)
    _need(f >= 0 and s >= 1 and 0 < p < 1)
    return math.exp(math.lgamma(f + s) - math.lgamma(f + 1) - math.lgamma(s) + s * math.log(p) + f * math.log1p(-p))


@func("HYPGEOMDIST", "successes, sample, all_successes, all", "stat")
def _hypgeomdist(x, n, m, total):
    x, n, m, total = (math.floor(number(v)) for v in (x, n, m, total))
    _need(max(0, n + m - total) <= x <= min(n, m) and 0 <= n <= total and 0 <= m <= total)

    def lc(a, b):
        return math.lgamma(a + 1) - math.lgamma(b + 1) - math.lgamma(a - b + 1)
    return math.exp(lc(m, x) + lc(total - m, n - x) - lc(total, n))


@func("POISSON POISSON.DIST", "events, mean, cumulative", "stat")
def _poisson(k, m, cum):
    k, m = math.floor(number(k)), number(m)
    _need(k >= 0 and m >= 0)
    if m == 0:
        return 1.0 if k == 0 or _flag(cum) else 0.0
    return _gamma_upper(k + 1, m) if _flag(cum) else math.exp(k * math.log(m) - m - math.lgamma(k + 1))


@func("EXPONDIST EXPON.DIST", "x, lambda, cumulative", "stat")
def _expondist(x, k, cum):
    x, k = number(x), number(k)
    _need(x >= 0 and k > 0)
    return -math.expm1(-k * x) if _flag(cum) else k * math.exp(-k * x)


@func("WEIBULL WEIBULL.DIST", "x, alpha, beta, cumulative", "stat")
def _weibull(x, a, b, cum):
    x, a, b = number(x), number(a), number(b)
    _need(x >= 0 and a > 0 and b > 0)
    return -math.expm1(-(x / b) ** a) if _flag(cum) else a / b ** a * x ** (a - 1) * math.exp(-(x / b) ** a)


@func("GAMMADIST GAMMA.DIST", "x, alpha, beta, cumulative", "stat")
def _gammadist(x, a, b, cum):
    x, a, b = number(x), number(a), number(b)
    _need(x >= 0 and a > 0 and b > 0)
    if _flag(cum):
        return _gamma_part(a, x / b)
    if x == 0:
        return 0.0 if a > 1 else 1 / b if a == 1 else _bad()
    return math.exp((a - 1) * math.log(x) - x / b - a * math.log(b) - math.lgamma(a))


@func("GAMMAINV GAMMA.INV", "probability, alpha, beta", "stat")
def _gammainv(p, a, b):
    p, a, b = number(p), number(a), number(b)
    _need(0 <= p < 1 and a > 0 and b > 0)
    return b * _inverse(lambda x: _gamma_part(a, x), p, 0.0, None) if p else 0


@func("GAMMALN GAMMALN.PRECISE", "x", "stat")
def _gammaln(x):
    _need(number(x) > 0)
    return math.lgamma(number(x))


if "GAMMA" not in FUNCS:
    func("GAMMA", "x", "stat")(lambda x: math.gamma(number(x)) if number(x) > 0 or number(x) % 1 else _bad())
    _new("GAMMA")


@func("BETADIST", "x, alpha, beta, [from], [to]", "stat")
def _betadist(x, a, b, low=0, high=1):
    x, a, b, low, high = map(number, (x, a, b, low, high))
    _need(a > 0 and b > 0 and low <= x <= high and low < high)
    return _beta_part((x - low) / (high - low), a, b)


@func("BETAINV BETA.INV", "probability, alpha, beta, [from], [to]", "stat")
def _betainv(p, a, b, low=0, high=1):
    p, a, b, low, high = map(number, (p, a, b, low, high))
    _need(0 < p <= 1 and a > 0 and b > 0 and low < high)
    return low + (high - low) * _inverse(lambda x: _beta_part(x, a, b), p, 0.0, 1.0)


func("CHIDIST CHISQ.DIST.RT", "x, freedom", "stat")(
    lambda x, n: _gamma_upper(math.floor(number(n)) / 2, number(x) / 2) if number(x) >= 0 and number(n) >= 1 else _bad())


@func("CHIINV CHISQ.INV.RT", "probability, freedom", "stat")
def _chiinv(p, n):
    p, n = number(p), math.floor(number(n))
    _need(0 < p <= 1 and n >= 1)
    return 2 * _inverse(lambda x: 1 - _gamma_upper(n / 2, x), 1 - p, 0.0, None) if p > 1e-9 else \
        2 * _inverse(lambda x: -_gamma_upper(n / 2, x), -p, 0.0, None)


@func("CHISQ.DIST", "x, freedom, cumulative", "stat")
def _chisq(x, n, cum):
    return _gammadist(x, math.floor(number(n)) / 2, 2, cum)


func("CHISQ.INV", "probability, freedom", "stat")(lambda p, n: _gammainv(p, math.floor(number(n)) / 2, 2))


@func("CHITEST CHISQ.TEST", "actual, expected", "stat", refs=True)
def _chitest(a, b):
    a, b = _table(a), _table(b)
    pairs = _pairs(a, b)
    _need(len(pairs) > 1, NA)
    _need(all(e for _x, e in pairs), DIV0)
    free = (a.height - 1) * (a.width - 1) if a.height > 1 and a.width > 1 else a.height * a.width - 1
    return _gamma_upper(free / 2, math.fsum((x - e) ** 2 / e for x, e in pairs) / 2)


@func("TDIST", "x, freedom, tails", "stat")
def _tdist(x, n, tails):
    x, n, tails = number(x), math.floor(number(n)), math.floor(number(tails))
    _need(x >= 0 and n >= 1 and tails in (1, 2))
    return tails * _t_tail(x, n)


@func("TINV T.INV.2T", "probability, freedom", "stat")
def _tinv(p, n):
    p, n = number(p), math.floor(number(n))
    _need(0 < p <= 1 and n >= 1)
    return _inverse(lambda x: -2 * _t_tail(x, n), -p, 0.0, None)


@func("T.DIST", "x, freedom, cumulative", "stat")
def _t_dist(x, n, cum):
    x, n = number(x), math.floor(number(n))
    _need(n >= 1)
    if _flag(cum):
        return 1 - _t_tail(x, n) if x >= 0 else _t_tail(-x, n)
    return math.exp(-_lbeta(n / 2, 0.5) - (n + 1) / 2 * math.log1p(x * x / n)) / math.sqrt(n)


func("T.DIST.2T", "x, freedom", "stat")(lambda x, n: _tdist(x, n, 2))


@func("T.DIST.RT", "x, freedom", "stat")
def _t_rt(x, n):
    return 1 - _t_dist(x, n, True)


@func("T.INV", "probability, freedom", "stat")
def _t_inv(p, n):
    p = number(p)
    _need(0 < p < 1)
    return -_tinv(2 * p, n) if p < 0.5 else _tinv(2 * (1 - p), n) if p > 0.5 else 0


def _f_tail(x, a, b):
    return _beta_part(b / (b + a * x), b / 2, a / 2)


func("FDIST F.DIST.RT", "x, freedom1, freedom2", "stat")(
    lambda x, a, b: _f_tail(number(x), math.floor(number(a)), math.floor(number(b)))
    if number(x) >= 0 and number(a) >= 1 and number(b) >= 1 else _bad())


@func("FINV F.INV.RT", "probability, freedom1, freedom2", "stat")
def _finv(p, a, b):
    p, a, b = number(p), math.floor(number(a)), math.floor(number(b))
    _need(0 < p <= 1 and a >= 1 and b >= 1)
    return _inverse(lambda x: -_f_tail(x, a, b), -p, 0.0, None)


func("F.INV", "probability, freedom1, freedom2", "stat")(lambda p, a, b: _finv(1 - number(p), a, b))


def _sample(a):
    v = _nums([a])
    _need(len(v) > 1, DIV0)
    return v


@func("FTEST F.TEST", "array, array", "stat", refs=True)
def _ftest(a, b):
    a, b = _sample(a), _sample(b)
    v, w = statistics.variance(a), statistics.variance(b)
    _need(v and w, DIV0)
    p = _f_tail(v / w, len(a) - 1, len(b) - 1)
    return 2 * min(p, 1 - p)


@func("TTEST T.TEST", "array, array, tails, type", "stat", refs=True)
def _ttest(a, b, tails, kind):
    tails, kind = _int(tails), _int(kind)
    _need(tails in (1, 2) and kind in (1, 2, 3))
    if kind == 1:
        d = [x - y for x, y in _pairs(a, b)]
        _need(len(d) > 1, DIV0)
        n = len(d) - 1
        t = statistics.mean(d) / math.sqrt(statistics.variance(d) / len(d))
    else:
        a, b = _sample(a), _sample(b)
        v, w, p, q = statistics.variance(a), statistics.variance(b), len(a), len(b)
        if kind == 2:
            n = p + q - 2
            s = math.sqrt(((p - 1) * v + (q - 1) * w) / n * (1 / p + 1 / q))
        else:
            s = math.sqrt(v / p + w / q)
            n = (v / p + w / q) ** 2 / ((v / p) ** 2 / (p - 1) + (w / q) ** 2 / (q - 1))
        t = (statistics.mean(a) - statistics.mean(b)) / s
    return tails * _t_tail(abs(t), n)


@func("ZTEST Z.TEST", "array, value, [deviation]", "stat", refs=True)
def _ztest(a, x, s=None):
    v = _nums([a])
    _need(v, NA)
    s = statistics.stdev(v) if s is None else _num(s)
    return 1 - _phi((statistics.mean(v) - _num(x)) / (s / math.sqrt(len(v))))


@func("CONFIDENCE CONFIDENCE.NORM", "alpha, deviation, size", "stat")
def _confidence(a, s, n):
    a, s, n = number(a), number(s), math.floor(number(n))
    _need(0 < a < 1 and s > 0 and n >= 1)
    return -_phi_inverse(a / 2) * s / math.sqrt(n)


@func("CONFIDENCE.T", "alpha, deviation, size", "stat")
def _confidence_t(a, s, n):
    return _tinv(a, number(n) - 1) * number(s) / math.sqrt(math.floor(number(n)))


@func("LOGNORMDIST", "x, mean, deviation", "stat")
def _lognormdist(x, m, s):
    x, m, s = number(x), number(m), number(s)
    _need(x > 0 and s > 0)
    return _phi((math.log(x) - m) / s)


func("LOGINV LOGNORM.INV", "probability, mean, deviation", "stat")(
    lambda p, m, s: math.exp(number(m) + number(s) * _phi_inverse(number(p))) if number(s) > 0 else _bad())
func("FISHER", "x", "stat")(lambda x: math.atanh(number(x)) if abs(number(x)) < 1 else _bad())
func("FISHERINV", "y", "stat")(lambda y: math.tanh(number(y)))
func("ERFC ERFC.PRECISE", "x", "math")(lambda x: math.erfc(number(x)))
func("ERF ERF.PRECISE", "from, [to]", "math")(
    lambda a, b=None: math.erf(number(a)) if b is None else math.erf(number(b)) - math.erf(number(a)))
func("DELTA", "number, [number]", "math")(lambda a, b=0: int(number(a) == number(b)))
func("GESTEP", "number, [step]", "math")(lambda a, b=0: int(number(a) >= number(b)))


@func("KURT", "number, ...", "stat", refs=True)
def _kurt(*a):
    v = _nums(a)
    n = len(v)
    _need(n > 3, DIV0)
    m, s = statistics.mean(v), statistics.stdev(v)
    _need(s, DIV0)
    return n * (n + 1) / ((n - 1) * (n - 2) * (n - 3)) * math.fsum(((x - m) / s) ** 4 for x in v) - 3 * (n - 1) ** 2 / ((n - 2) * (n - 3))


@func("SKEW", "number, ...", "stat", refs=True)
def _skew(*a):
    v = _nums(a)
    n = len(v)
    _need(n > 2, DIV0)
    m, s = statistics.mean(v), statistics.stdev(v)
    _need(s, DIV0)
    return n / ((n - 1) * (n - 2)) * math.fsum(((x - m) / s) ** 3 for x in v)


for _n, _f, _least in (("STDEVA", statistics.stdev, 2), ("STDEVPA", statistics.pstdev, 1), ("VARA", statistics.variance, 2),
                       ("VARPA", statistics.pvariance, 1)):
    @func(_n, "value, ...", "stat", refs=True)
    def _spread(*a, f=_f, least=_least):
        v = _nums_a(a)
        _need(len(v) >= least, DIV0)
        return f(v)


@func("TRIMMEAN", "range, share", "stat", refs=True)
def _trimmean(a, p):
    v, p = sorted(_nums([a])), _num(p)
    _need(v and 0 <= p < 1)
    k = int(len(v) * p / 2 + 1e-9)
    return math.fsum(v[k:len(v) - k]) / (len(v) - 2 * k)


@func("PERCENTRANK PERCENTRANK.INC", "range, x, [digits]", "stat", refs=True)
def _percentrank(a, x, digits=3):
    v, x, digits = sorted(_nums([a])), _num(x), _int(digits, 3)
    _need(v and digits >= 1)
    _need(v[0] <= x <= v[-1], NA)
    if len(v) == 1:
        return 1
    below = sum(1 for y in v if y < x)
    if x in v:
        p = below / (len(v) - 1)
    else:
        lo, hi = v[below - 1], v[below]
        p = (below - 1 + (x - lo) / (hi - lo)) / (len(v) - 1)
    return math.floor(p * 10 ** digits + 1e-9) / 10 ** digits


@func("PROB", "values, probabilities, from, [to]", "stat", refs=True)
def _prob(x, p, a, b=None):
    a = _num(a)
    b = a if b is None else _num(b)
    pairs = _pairs(x, p)
    _need(abs(math.fsum(q for _x, q in pairs) - 1) < 1e-6 and all(0 <= q <= 1 for _x, q in pairs))
    return math.fsum(q for v, q in pairs if a <= v <= b)


@func("FREQUENCY", "values, limits", "stat", refs=True)
def _frequency(a, bins):
    v, limits = _nums([a]), _nums([bins])
    order = sorted(set(limits))
    counts = dict.fromkeys(order, 0)
    over = 0
    for x in v:
        k = next((b for b in order if x <= b), None)
        if k is None:
            over += 1
        else:
            counts[k] += 1
    return Arr([[counts.pop(b, 0)] for b in limits] + [[over]])


# lines through points
def _known(ys, xs):
    """([y], [[x1, x2...] of each y], do the ys lie in a row?)"""
    ys = _table(ys)
    m = _matrix(ys)
    row = ys.height == 1 and ys.width > 1
    y = m[0] if row else [r[0] for r in m]
    if not row and ys.width > 1:
        y = [v for r in m for v in r]
    if xs is None:
        return y, [[i + 1] for i in range(len(y))], row
    x = _matrix(xs)
    if len(x) * len(x[0]) == len(y):
        rows = [[v] for r in x for v in r]
    else:
        rows = [list(r) for r in zip(*x)] if row else x
    _need(len(rows) == len(y), REF)
    return y, rows, row


def _fit(y, rows, const):
    """The least squares: coefficients of each x and the constant."""
    k = len(rows[0])
    if const:                       # from the means the sums keep more digits
        my = math.fsum(y) / len(y)
        mx = [math.fsum(r[j] for r in rows) / len(rows) for j in range(k)]
    else:
        my, mx = 0.0, [0.0] * k
    a = [[v - m for v, m in zip(r, mx)] for r in rows]
    t = [v - my for v in y]
    left = [[math.fsum(r[i] * r[j] for r in a) for j in range(k)] for i in range(k)]
    right = [[math.fsum(r[i] * v for r, v in zip(a, t))] for i in range(k)]
    out = _solve_rows(left, right)[0]
    if out is None:                 # columns that repeat others get zeros
        keep = []
        for j in range(k):
            sub = keep + [j]
            if _solve_rows([[left[p][q] for q in sub] for p in sub], [[] for _p in sub])[0] is not None:
                keep = sub
        part = _solve_rows([[left[p][q] for q in keep] for p in keep], [right[p] for p in keep])[0] if keep else []
        out = [[0.0] for _j in range(k)]
        for j, v in zip(keep, part):
            out[j] = v
    b = [v[0] for v in out]
    return b, my - math.fsum(p * q for p, q in zip(b, mx)), left


def _line(ys, xs, const, stats, power):
    y, rows, _row = _known(ys, xs)
    if power:
        _need(all(v > 0 for v in y))
        y = [math.log(v) for v in y]
    const = const is None or _flag(_one(const))
    b, c, left = _fit(y, rows, const)
    show = math.exp if power else (lambda v: v)
    first = [show(v) for v in reversed(b)] + [show(c) if const or not power else 1.0]
    if stats is None or not _flag(_one(stats)):
        return Arr([first])
    n, k = len(y), len(b)
    res = math.fsum((v - c - math.fsum(p * q for p, q in zip(b, r))) ** 2 for v, r in zip(y, rows))
    m = math.fsum(y) / n if const else 0
    total = math.fsum((v - m) ** 2 for v in y)
    free = n - k - (1 if const else 0)
    var = res / free if free > 0 else 0
    inv = _solve_rows(left, [[float(i == j) for j in range(k)] for i in range(k)])[0]
    se = [math.sqrt(max(0, var * inv[i][i])) for i in range(k)] if inv else [0] * k
    means = [math.fsum(r[j] for r in rows) / n for j in range(k)]
    sc = math.sqrt(max(0, var * (1 / n + (math.fsum(means[i] * inv[i][j] * means[j] for i in range(k) for j in range(k)) if inv else 0)))) \
        if const else NA
    pad = [NA] * (k - 1)
    f = (total - res) / k / var if var else NUM
    return Arr([first, list(reversed(se)) + [sc], [1 - res / total if total else 1, math.sqrt(var)] + pad, [f, free] + pad,
                [total - res, res] + pad])


func("LINEST", "known_y, [known_x], [constant], [statistics]", "stat", refs=True)(
    lambda y, x=None, c=None, s=None: _line(y, x, c, s, False))
func("LOGEST", "known_y, [known_x], [constant], [statistics]", "stat", refs=True)(
    lambda y, x=None, c=None, s=None: _line(y, x, c, s, True))


def _trend(ys, xs, new, const, power):
    y, rows, row = _known(ys, xs)
    if power:
        _need(all(v > 0 for v in y))
        y = [math.log(v) for v in y]
    b, c, _left = _fit(y, rows, const is None or _flag(_one(const)))
    if new is None:
        points = rows
        shape = (1, len(rows)) if row else (len(rows), 1)
        ys_ = _table(ys)
        shape = ys_.height, ys_.width
    else:
        m = _matrix(new)
        if len(b) == 1:
            points, shape = [[v] for r in m for v in r], (len(m), len(m[0]))
        else:
            points = [list(r) for r in zip(*m)] if row else m
            shape = (1, len(points)) if row else (len(points), 1)
            _need(all(len(p) == len(b) for p in points), REF)
    out = [c + math.fsum(p * q for p, q in zip(b, r)) for r in points]
    out = [math.exp(v) for v in out] if power else out
    return Arr([out[i * shape[1]:(i + 1) * shape[1]] for i in range(shape[0])])


func("TREND", "known_y, [known_x], [new_x], [constant]", "stat", refs=True)(
    lambda y, x=None, n=None, c=None: _trend(y, x, n, c, False))
func("GROWTH", "known_y, [known_x], [new_x], [constant]", "stat", refs=True)(
    lambda y, x=None, n=None, c=None: _trend(y, x, n, c, True))


@func("STEYX", "known_y, known_x", "stat", refs=True)
def _steyx(ys, xs):
    pairs = _pairs(ys, xs)
    _need(len(pairs) > 2, DIV0)
    y, rows = [p[0] for p in pairs], [[p[1]] for p in pairs]
    b, c, _l = _fit(y, rows, True)
    return math.sqrt(math.fsum((v - c - b[0] * r[0]) ** 2 for v, r in zip(y, rows)) / (len(y) - 2))


# ---------------------------------------------------------------- databases on a sheet
def _column(base, field):
    base = _table(base)
    field = _one(field)
    if field is None:
        return None
    if isinstance(field, str):
        for j in range(base.width):
            head = _cell(base, 0, j)
            if isinstance(head, str) and head.strip().lower() == field.strip().lower():
                return j
        raise VALUE
    j = int(number(field)) - 1
    _need(0 <= j < base.width, VALUE)
    return j


def _cell(a, i, j):
    return a.at(i, j) if isinstance(a, Area) else a.rows[i][j]


def _records(base, field, conditions):
    """Values of the field in the records that fit any row of the conditions."""
    base, cond = _table(base), _table(conditions)
    j = _column(base, field)
    heads = [str(_cell(base, 0, k)).strip().lower() for k in range(base.width)]
    tests = []
    for i in range(1, cond.height):
        line = []
        for k in range(cond.width):
            head, c = _cell(cond, 0, k), _cell(cond, i, k)
            if c is None or c == "":
                continue
            name = "" if head is None else str(head).strip().lower()
            if name not in heads:
                if isinstance(c, bool):             # a formula instead of a condition
                    line.append((None, c))
                    continue
                raise VALUE
            if isinstance(c, str) and not re.match("[<>=]", c) and not c.endswith("*"):
                c += "*"                            # a text means "begins with"
            line.append((heads.index(name), criterion(c)))
        tests.append(line)
    last = base.used()[2] - base.r1 if isinstance(base, Area) else base.height - 1
    out = []
    for i in range(1, last + 1):
        if any(all(t if k is None else t(_cell(base, i, k)) for k, t in line) for line in tests):
            out.append(_cell(base, i, j) if j is not None else 1)
    return out


def _database(name, fn, least=0):
    @func(name, "table, field, conditions", "stat", refs=True)
    def run(base, field, conditions):
        v = _records(base, field, conditions)
        for x in v:
            if isinstance(x, XlError):
                raise x
        v = [x for x in v if type(x) in (int, float)]
        _need(len(v) >= least, DIV0)
        return finite(fn(v))


_database("DSUM", math.fsum)
_database("DCOUNT", len)
_database("DAVERAGE", statistics.mean, 1)
_database("DMAX", lambda v: max(v, default=0))
_database("DMIN", lambda v: min(v, default=0))
_database("DPRODUCT", lambda v: math.exp(0) * _product(v))
_database("DSTDEV", statistics.stdev, 2)
_database("DSTDEVP", statistics.pstdev, 1)
_database("DVAR", statistics.variance, 2)
_database("DVARP", statistics.pvariance, 1)


def _product(v):
    out = 1 if v else 0
    for x in v:
        out *= x
    return out


@func("DCOUNTA", "table, field, conditions", "stat", refs=True)
def _dcounta(base, field, conditions):
    return sum(1 for v in _records(base, field, conditions) if v is not None)


@func("DGET", "table, field, conditions", "lookup", refs=True)
def _dget(base, field, conditions):
    v = _records(base, field, conditions)
    _need(v, VALUE)
    _need(len(v) == 1)
    return _one(v[0])


# ---------------------------------------------------------------- information, text
@func("ERROR.TYPE", "value", "info", lazy=True)
def _error_type(eng, sheet, node):
    try:
        v = _arg(eng, sheet, node)
        v = v.first() if isinstance(v, Arr) else v
    except XlError as e:
        v = e
    if isinstance(v, XlError) and v.code in _ERROR_NUMBERS:
        return _ERROR_NUMBERS[v.code]
    raise NA


@func("ISREF", "value", "info", lazy=True)
def _isref(eng, sheet, node):
    try:
        return node is not None and isinstance(eng.ref(node, sheet), Area)
    except XlError:
        return False


@func("AREAS", "range", "lookup", lazy=True)
def _areas(eng, sheet, node):
    if node[0] == "union":
        return len(node[1])
    _need(isinstance(eng.ref(node, sheet), Area), VALUE)
    return 1


@func("INFO", "text", "info")
def _information(what):
    return {"recalc": "Automatic", "numfile": 1, "system": "pcdos", "release": "16.0"}.get(text(what).lower()) or _bad(VALUE)


for _n in ("LEN", "LEFT", "RIGHT", "MID", "FIND", "SEARCH", "REPLACE"):       # the same for letters of two bytes
    if _n in FUNCS:
        FUNCS[_n + "B"] = FUNCS[_n]
if "DOLLAR" in FUNCS:
    FUNCS["USDOLLAR"] = FUNCS["DOLLAR"]
func("ASC", "text", "text")(lambda s: "".join(chr(ord(c) - 0xFEE0) if 0xFF01 <= ord(c) <= 0xFF5E else " " if c == "\u3000" else c
                                               for c in text(s)))
func("DBCS JIS", "text", "text")(lambda s: "".join(chr(ord(c) + 0xFEE0) if 0x21 <= ord(c) <= 0x7E else "\u3000" if c == " " else c
                                                   for c in text(s)))
func("PHONETIC", "text", "text")(text)


# ---------------------------------------------------------------- money
def _amounts(*a):
    return [number(x) for x in a]


@func("ISPMT", "rate, period, periods, present", "money")
def _ispmt(rate, per, n, pv):
    rate, per, n, pv = _amounts(rate, per, n, pv)
    _need(n, DIV0)
    return pv * rate * (per / n - 1)


@func("MIRR", "values, finance_rate, reinvest_rate", "money", refs=True)
def _mirr(a, finance, again):
    v, finance, again = _nums([a]), _num(finance), _num(again)
    n = len(v)
    plus = math.fsum(x / (1 + again) ** i for i, x in enumerate(v) if x > 0)
    minus = math.fsum(x / (1 + finance) ** i for i, x in enumerate(v) if x < 0)
    _need(plus and minus and n > 1, DIV0)
    return (-plus * (1 + again) ** n / (minus * (1 + again))) ** (1 / (n - 1)) - 1


@func("FVSCHEDULE", "present, rates", "money", refs=True)
def _fvschedule(pv, rates):
    out = _num(pv)
    for r in _nums([rates]):
        out *= 1 + r
    return out


@func("DB", "cost, salvage, life, period, [months]", "money")
def _db(cost, salvage, life, per, months=12):
    cost, salvage, life, per, months = _amounts(cost, salvage, life, per, months)
    life, per, months = int(life), int(per), int(months)
    _need(cost >= 0 and salvage >= 0 and life > 0 and 1 <= per <= life + (months < 12) and 1 <= months <= 12)
    if not cost:
        return 0
    rate = round(1 - (salvage / cost) ** (1 / life), 3)
    total = part = cost * rate * months / 12
    for i in range(2, per + 1):
        part = (cost - total) * rate * ((12 - months) / 12 if i == life + 1 else 1)
        total += part
    return part


@func("VDB", "cost, salvage, life, from, to, [factor], [no_switch]", "money")
def _vdb(cost, salvage, life, a, b, factor=2, keep=False):
    cost, salvage, life, a, b, factor = _amounts(cost, salvage, life, a, b, factor)
    keep = _flag(keep)
    _need(0 <= a <= b <= life and life > 0 and cost >= 0 and salvage >= 0 and factor > 0)
    left, out = cost, 0.0
    linear = None
    for i in range(math.ceil(b)):
        if linear is None:
            part = min(left * factor / life, max(0, left - salvage))
            if not keep:
                straight = max(0, left - salvage) / (life - i)
                if straight > part:
                    linear = part = straight
        else:
            part = linear
        share = max(0, min(b, i + 1) - max(a, i))
        out += part * share
        left -= part
    return out


def _through(rate, n, pv, first, last, kind):
    from .functions import _interest
    rate, n, pv, first, last, kind = _amounts(rate, n, pv, first, last, kind)
    _need(rate > 0 and n > 0 and pv > 0 and 1 <= first <= last <= n and kind in (0, 1))
    return [_interest(rate, i, n, pv, 0, kind) for i in range(math.ceil(first), int(last) + 1)]


func("CUMIPMT", "rate, periods, present, from, to, type", "money")(lambda *a: math.fsum(i for i, _p in _through(*a)))
func("CUMPRINC", "rate, periods, present, from, to, type", "money")(lambda *a: math.fsum(p - i for i, p in _through(*a)))


@func("DOLLARDE", "price, fraction", "money")
def _dollarde(x, n):
    x, n = number(x), math.floor(number(n))
    _need(n >= 0)
    _need(n, DIV0)
    whole = math.trunc(x)
    return whole + (x - whole) * 10 ** math.ceil(math.log10(n) if n > 1 else 1) / n


@func("DOLLARFR", "price, fraction", "money")
def _dollarfr(x, n):
    x, n = number(x), math.floor(number(n))
    _need(n >= 0)
    _need(n, DIV0)
    whole = math.trunc(x)
    return whole + (x - whole) * n / 10 ** math.ceil(math.log10(n) if n > 1 else 1)


# bonds: how days are counted
def _basis(b):
    b = math.floor(number(b)) if b is not None else 0
    _need(0 <= b <= 4)
    return b


def _days(a, b, basis):
    if basis == 0:
        return _days360(a, b)
    if basis == 4:
        return _days360(a, b, True)
    return math.floor(number(b)) - math.floor(number(a))


def _year_part(a, b, basis):
    return FUNCS["YEARFRAC"].fn(a, b, basis)


def _bill(first, last):
    days = math.floor(number(last)) - math.floor(number(first))
    _need(0 < days <= 366)
    return days


@func("TBILLPRICE", "settlement, maturity, discount", "money")
def _tbillprice(a, b, d):
    d = number(d)
    out = 100 * (1 - d * _bill(a, b) / 360)
    _need(d > 0 and out > 0)
    return out


@func("TBILLYIELD", "settlement, maturity, price", "money")
def _tbillyield(a, b, p):
    p = number(p)
    _need(p > 0)
    return (100 - p) / p * 360 / _bill(a, b)


@func("TBILLEQ", "settlement, maturity, discount", "money")
def _tbilleq(a, b, d):
    d, n = number(d), _bill(a, b)
    _need(d > 0)
    if n <= 182:
        return 365 * d / (360 - d * n)
    p, y = (100 - d * 100 * n / 360) / 100, n / (366 if n == 366 else 365)
    return (-2 * y + 2 * math.sqrt(y * y - (2 * y - 1) * (1 - 1 / p))) / (2 * y - 1)


func("DISC", "settlement, maturity, price, redemption, [basis]", "money")(
    lambda a, b, p, r, k=0: (number(r) - number(p)) / number(r) / _year_part(a, b, _basis(k)))
func("INTRATE", "settlement, maturity, investment, redemption, [basis]", "money")(
    lambda a, b, p, r, k=0: (number(r) - number(p)) / number(p) / _year_part(a, b, _basis(k)))
func("RECEIVED", "settlement, maturity, investment, discount, [basis]", "money")(
    lambda a, b, p, d, k=0: number(p) / (1 - number(d) * _year_part(a, b, _basis(k))))
func("PRICEDISC", "settlement, maturity, discount, redemption, [basis]", "money")(
    lambda a, b, d, r, k=0: number(r) * (1 - number(d) * _year_part(a, b, _basis(k))))
func("YIELDDISC", "settlement, maturity, price, redemption, [basis]", "money")(
    lambda a, b, p, r, k=0: (number(r) / number(p) - 1) / _year_part(a, b, _basis(k)))
func("ACCRINTM", "issue, settlement, rate, [par], [basis]", "money")(
    lambda a, b, r, par=1000, k=0: number(par) * number(r) * _year_part(a, b, _basis(k)))


@func("PRICEMAT", "settlement, maturity, issue, rate, yield, [basis]", "money")
def _pricemat(s, m, i, r, y, k=0):
    r, y, k = number(r), number(y), _basis(k)
    im, sm, si = _year_part(i, m, k), _year_part(s, m, k), _year_part(i, s, k)
    return (100 + im * r * 100) / (1 + sm * y) - si * r * 100


@func("YIELDMAT", "settlement, maturity, issue, rate, price, [basis]", "money")
def _yieldmat(s, m, i, r, p, k=0):
    r, p, k = number(r), number(p), _basis(k)
    im, sm, si = _year_part(i, m, k), _year_part(s, m, k), _year_part(i, s, k)
    return ((1 + im * r) / (p / 100 + si * r) - 1) / sm


def _coupons(settlement, maturity, freq, basis):
    """(previous coupon, next coupon, how many are left) as numbers of days"""
    s, m, freq = math.floor(number(settlement)), math.floor(number(maturity)), math.floor(number(freq))
    _need(freq in (1, 2, 4) and s < m)
    step = FUNCS["EDATE"].fn
    last = _day(m)
    end = (last + datetime.timedelta(1)).day == 1
    n = 0
    while True:
        d = step(m, -12 // freq * (n + 1))
        if end:
            d = FUNCS["EOMONTH"].fn(m, -12 // freq * (n + 1))
        n += 1
        if d <= s:
            nxt = m if n == 1 else (FUNCS["EOMONTH"] if end else FUNCS["EDATE"]).fn(m, -12 // freq * (n - 1))
            return d, nxt, n
        _need(n < 5000)


def _period(prev, nxt, freq, basis):
    freq = math.floor(number(freq))
    return nxt - prev if basis == 1 else 365 / freq if basis == 3 else 360 / freq


func("COUPPCD", "settlement, maturity, frequency, [basis]", "money")(lambda s, m, f, k=0: _coupons(s, m, f, _basis(k))[0])
func("COUPNCD", "settlement, maturity, frequency, [basis]", "money")(lambda s, m, f, k=0: _coupons(s, m, f, _basis(k))[1])
func("COUPNUM", "settlement, maturity, frequency, [basis]", "money")(lambda s, m, f, k=0: _coupons(s, m, f, _basis(k))[2])
func("COUPDAYBS", "settlement, maturity, frequency, [basis]", "money")(
    lambda s, m, f, k=0: _days(_coupons(s, m, f, _basis(k))[0], math.floor(number(s)), _basis(k)))


@func("COUPDAYS", "settlement, maturity, frequency, [basis]", "money")
def _coupdays(s, m, f, k=0):
    prev, nxt, _n = _coupons(s, m, f, _basis(k))
    return _period(prev, nxt, f, _basis(k))


@func("COUPDAYSNC", "settlement, maturity, frequency, [basis]", "money")
def _coupdaysnc(s, m, f, k=0):
    k = _basis(k)
    prev, nxt, _n = _coupons(s, m, f, k)
    if k in (0, 4):
        return _period(prev, nxt, f, k) - _days(prev, math.floor(number(s)), k)
    return nxt - math.floor(number(s))


def _price(s, m, rate, y, red, f, k):
    prev, nxt, n = _coupons(s, m, f, k)
    f = math.floor(number(f))
    e = _period(prev, nxt, f, k)
    a = _days(prev, math.floor(number(s)), k)
    dsc = e - a if k in (0, 4) else nxt - math.floor(number(s))
    c = 100 * rate / f
    if n == 1:
        return (red + c) / (1 + dsc / e * y / f) - c * a / e
    q = 1 + y / f
    return red / q ** (n - 1 + dsc / e) + math.fsum(c / q ** (i + dsc / e) for i in range(n)) - c * a / e


@func("PRICE", "settlement, maturity, rate, yield, redemption, frequency, [basis]", "money")
def _bond_price(s, m, rate, y, red, f, k=0):
    rate, y, red = _amounts(rate, y, red)
    _need(rate >= 0 and y >= 0 and red > 0)
    return _price(s, m, rate, y, red, f, _basis(k))


@func("YIELD", "settlement, maturity, rate, price, redemption, frequency, [basis]", "money")
def _bond_yield(s, m, rate, p, red, f, k=0):
    rate, p, red, k = number(rate), number(p), number(red), _basis(k)
    _need(rate >= 0 and p > 0 and red > 0)
    return solve(lambda y: _price(s, m, rate, y, red, f, k) - p, max(rate, 0.05), low=-0.99, high=100)


@func("DURATION", "settlement, maturity, coupon, yield, frequency, [basis]", "money")
def _duration(s, m, c, y, f, k=0):
    c, y, k = number(c), number(y), _basis(k)
    _need(c >= 0 and y >= 0)
    prev, nxt, n = _coupons(s, m, f, k)
    f = math.floor(number(f))
    e = _period(prev, nxt, f, k)
    a = _days(prev, math.floor(number(s)), k)
    w = (e - a if k in (0, 4) else nxt - math.floor(number(s))) / e
    q, pay = 1 + y / f, 100 * c / f
    flows = [(i + w, (pay + (100 if i == n - 1 else 0)) / q ** (i + w)) for i in range(n)]
    return math.fsum(t * v for t, v in flows) / math.fsum(v for _t, v in flows) / f


func("MDURATION", "settlement, maturity, coupon, yield, frequency, [basis]", "money")(
    lambda s, m, c, y, f, k=0: _duration(s, m, c, y, f, k) / (1 + number(y) / math.floor(number(f))))


@func("ACCRINT", "issue, first, settlement, rate, par, frequency, [basis], [method]", "money")
def _accrint(issue, _first, settle, rate, par, f, k=0, _method=True):
    rate, par, f = number(rate), 1000 if par is None else number(par), math.floor(number(f))
    _need(rate > 0 and par > 0 and f in (1, 2, 4) and number(issue) < number(settle))
    return par * rate * _year_part(issue, settle, _basis(k))


def _amort_dates(cost, bought, first, salvage, per, rate, basis):
    cost, salvage, per, rate = number(cost), number(salvage), int(number(per)), number(rate)
    _need(cost >= salvage >= 0 and per >= 0 and rate > 0)
    return cost, salvage, per, rate, _year_part(bought, first, _basis(basis))


@func("AMORLINC", "cost, bought, first, salvage, period, rate, [basis]", "money")
def _amorlinc(cost, bought, first, salvage, per, rate, basis=0):
    cost, salvage, per, rate, part = _amort_dates(cost, bought, first, salvage, per, rate, basis)
    zero, one = cost * rate * part, cost * rate
    if per == 0:
        return min(zero, cost - salvage)
    return max(0, min(one, cost - salvage - zero - one * (per - 1)))


@func("AMORDEGRC", "cost, bought, first, salvage, period, rate, [basis]", "money")
def _amordegrc(cost, bought, first, salvage, per, rate, basis=0):
    cost, salvage, per, rate, part = _amort_dates(cost, bought, first, salvage, per, rate, basis)
    life = 1 / rate
    rate *= 1 if life < 3 else 1.5 if life < 5 else 2 if life <= 6 else 2.5
    value = math.floor(part * rate * cost + 0.5)
    cost -= value
    rest = cost - salvage
    for i in range(per):
        value = math.floor(rate * cost + 0.5)
        rest -= value
        if rest < 0:
            return math.floor(cost * 0.5 + 0.5) if per - i in (0, 1) else 0
        cost -= value
    return value


# ---------------------------------------------------------------- complex numbers
def _complex(v):
    """(number, its letter)"""
    if type(v) in (int, float):
        return complex(v), None
    s = text(v).strip().replace(" ", "")
    if not s:
        return 0j, None
    m = re.match(r"([-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?)?(?:([-+]?(?:(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?)?)([ij]))?$", s)
    if not m:
        raise NUM
    re_, im, letter = m.groups()
    if letter and re_ and im == "" and s[len(re_)] == letter:       # "3i" was read as 3 and i
        re_, im = None, re_
    return complex(float(re_ or 0), 0 if letter is None else float(im + "1" if im in ("", "+", "-") else im)), letter


def _show_part(x):
    s = "%.15g" % x
    return s.upper().replace("E+0", "E+").replace("E-0", "E-")


def _show_complex(z, letter):
    letter = letter or "i"
    a, b = z.real, z.imag
    a, b = (0.0 if abs(a) < 1e-300 else a), (0.0 if abs(b) < 1e-300 else b)
    if not b:
        return _show_part(a)
    im = {1.0: "", -1.0: "-"}.get(b, _show_part(b)) + letter
    return im if not a else _show_part(a) + ("+" if b > 0 else "") + im


@func("COMPLEX", "real, imaginary, [letter]", "math")
def _make_complex(a, b, letter="i"):
    _need(letter in ("i", "j"), VALUE)
    return _show_complex(complex(number(a), number(b)), letter)


for _n, _f in (("IMREAL", lambda z: z.real), ("IMAGINARY", lambda z: z.imag), ("IMABS", abs),
               ("IMARGUMENT", lambda z: cmath.phase(z) if z else _bad(DIV0))):
    func(_n, "complex", "math")(lambda v, f=_f: f(_complex(v)[0]))
for _n, _f in (("IMCONJUGATE", lambda z: z.conjugate()), ("IMSQRT", cmath.sqrt), ("IMEXP", cmath.exp), ("IMSIN", cmath.sin), ("IMCOS", cmath.cos),
               ("IMLN", lambda z: cmath.log(z) if z else _bad()), ("IMLOG10", lambda z: cmath.log10(z) if z else _bad()),
               ("IMLOG2", lambda z: cmath.log(z) / math.log(2) if z else _bad()), ("IMTAN", cmath.tan), ("IMSINH", cmath.sinh), ("IMCOSH", cmath.cosh)):
    @func(_n, "complex", "math")
    def _im(v, f=_f):
        z, letter = _complex(v)
        return _show_complex(f(z), letter)


@func("IMPOWER", "complex, power", "math")
def _impower(v, n):
    z, letter = _complex(v)
    n = number(n)
    _need(z or n > 0)
    return _show_complex(cmath.rect(abs(z) ** n, cmath.phase(z) * n) if z else 0j, letter)


def _im_two(name, fn):
    @func(name, "complex, complex", "math")
    def run(a, b):
        (x, p), (y, q) = _complex(a), _complex(b)
        return _show_complex(fn(x, y), p or q)


_im_two("IMSUB", lambda x, y: x - y)
_im_two("IMDIV", lambda x, y: x / y if y else _bad())


@func("IMSUM", "complex, ...", "math", refs=True)
def _imsum(*a):
    got = [_complex(_one(v)) for v in _all(a) if v is not None]
    return _show_complex(sum(z for z, _l in got), next((q for _z, q in got if q), None))


@func("IMPRODUCT", "complex, ...", "math", refs=True)
def _improduct(*a):
    got = [_complex(_one(v)) for v in _all(a) if v is not None]
    out = 1 + 0j
    for z, _l in got:
        out *= z
    return _show_complex(out, next((q for _z, q in got if q), None))


# ---------------------------------------------------------------- Bessel functions
def _integral(f, a, b, n=2000):
    h = (b - a) / n
    return h / 3 * (f(a) + f(b) + 4 * math.fsum(f(a + i * h) for i in range(1, n, 2)) + 2 * math.fsum(f(a + i * h) for i in range(2, n, 2)))


def _order(x, n):
    x, n = number(x), math.floor(number(n))
    _need(n >= 0)
    return x, n


@func("BESSELJ", "x, order", "math")
def _besselj(x, n):
    x, n = _order(x, n)
    return _integral(lambda t: math.cos(n * t - x * math.sin(t)), 0, math.pi) / math.pi


@func("BESSELI", "x, order", "math")
def _besseli(x, n):
    x, n = _order(x, n)
    return finite(_integral(lambda t: math.exp(x * math.cos(t)) * math.cos(n * t), 0, math.pi) / math.pi)


@func("BESSELK", "x, order", "math")
def _besselk(x, n):
    x, n = _order(x, n)
    _need(x > 0)
    top = math.acosh(750 / x + 1)
    return _integral(lambda t: math.exp(-x * math.cosh(t)) * math.cosh(n * t), 0, top, 4000)


@func("BESSELY", "x, order", "math")
def _bessely(x, n):
    x, n = _order(x, n)
    _need(x > 0)

    def zero(k):
        return _integral(lambda t: math.sin(x * math.sin(t) - k * t), 0, math.pi) / math.pi - \
            _integral(lambda t: (math.exp(k * t) + (-1) ** k * math.exp(-k * t)) * math.exp(-x * math.sinh(t)), 0, math.asinh(750 / x), 6000) / math.pi
    a, b = zero(0), zero(1)
    for k in range(1, n):
        a, b = b, 2 * k / x * b - a
    return a if n == 0 else b


# ---------------------------------------------------------------- units
_PREFIX = {"Y": 1e24, "Z": 1e21, "E": 1e18, "P": 1e15, "T": 1e12, "G": 1e9, "M": 1e6, "k": 1e3, "h": 1e2, "da": 1e1, "e": 1e1, "d": 1e-1,
           "c": 1e-2, "m": 1e-3, "u": 1e-6, "n": 1e-9, "p": 1e-12, "f": 1e-15, "a": 1e-18, "z": 1e-21, "y": 1e-24}
_UNITS = {}
for _kind, _table_ in {
    "mass": "*g 1|sg 14593.9029372064|lbm 453.59237|*u 1.66053100460465e-24|ozm 28.349523125|grain 0.06479891|cwt 45359.237|shweight 45359.237"
            "|uk_cwt 50802.34544|lcwt 50802.34544|hweight 50802.34544|stone 6350.29318|ton 907184.74|uk_ton 1016046.9088|LTON 1016046.9088|brton 1016046.9088",
    "length": "*m 1|mi 1609.344|Nmi 1852|in 0.0254|ft 0.3048|yd 0.9144|*ang 1e-10|ell 1.143|*ly 9.46073047258080e15|*parsec 3.08567758128155e16"
              "|*pc 3.08567758128155e16|Picapt 0.000352777777777778|Pica 0.000352777777777778|pica 0.00423333333333333|survey_mi 1609.34721869444",
    "time": "yr 31557600|day 86400|d 86400|hr 3600|mn 60|min 60|*sec 1|*s 1",
    "pressure": "*Pa 1|*p 1|*atm 101325|*at 101325|*mmHg 133.322|psi 6894.75729316836|Torr 133.322368421053",
    "force": "*N 1|*dyn 1e-5|*dy 1e-5|lbf 4.4482216152605|*pond 0.00980665",
    "energy": "*J 1|*e 1e-7|*c 4.184|*cal 4.1868|*eV 1.602176487e-19|*ev 1.602176487e-19|HPh 2684519.53769617|hh 2684519.53769617|*Wh 3600|*wh 3600"
              "|flb 1.3558179483314|BTU 1055.05585262|btu 1055.05585262",
    "power": "HP 745.69987158227|h 745.69987158227|PS 735.49875|*W 1|*w 1",
    "magnet": "*T 1|*ga 0.0001",
    "volume": "tsp 0.00492892159375|tspm 0.005|tbs 0.01478676478125|oz 0.0295735295625|cup 0.2365882365|pt 0.473176473|us_pt 0.473176473"
              "|uk_pt 0.56826125|qt 0.946352946|uk_qt 1.1365225|gal 3.785411784|uk_gal 4.54609|*l 1|*L 1|*lt 1|ang3 1e-27|ang^3 1e-27|barrel 158.987294928"
              "|bushel 35.23907016688|ft3 28.316846592|ft^3 28.316846592|in3 0.016387064|in^3 0.016387064|m3 1000|m^3 1000|mi3 4168181825440.58"
              "|yd3 764.554857984|yd^3 764.554857984|GRT 2831.6846592|regton 2831.6846592|MTON 1132.67386368",
    "area": "uk_acre 4046.8564224|us_acre 4046.87260987425|*ar 100|ft2 0.09290304|ft^2 0.09290304|*ha 10000|in2 0.00064516|in^2 0.00064516"
            "|m2 1|m^2 1|Morgen 2500|mi2 2589988.110336|mi^2 2589988.110336|Nmi2 3429904|yd2 0.83612736|yd^2 0.83612736",
    "data": "*bit 1|*byte 8", "speed": "admkn 0.514773333333333|kn 0.514444444444444|*m/h 0.000277777777777778|*m/hr 0.000277777777777778"
            "|mph 0.44704|*m/s 1|*m/sec 1"}.items():
    for _part in _table_.split("|"):
        _name, _size = _part.split(" ")
        _UNITS[_name.lstrip("*")] = _kind, float(_size), _name[0] == "*"
_HEAT = {"C": (1, 273.15), "cel": (1, 273.15), "F": (5 / 9, 459.67 * 5 / 9), "fah": (5 / 9, 459.67 * 5 / 9), "K": (1, 0), "kel": (1, 0),
         "Rank": (5 / 9, 0), "Reau": (1.25, 273.15)}


def _unit(name):
    if name in _UNITS:
        return _UNITS[name][:2]
    for n in (2, 1):
        got = _UNITS.get(name[n:])
        if got and got[2] and name[:n] in _PREFIX:
            return got[0], got[1] * _PREFIX[name[:n]]
        if got and got[0] == "data" and name[:n] in ("ki", "Mi", "Gi", "Ti", "Pi"):
            return got[0], got[1] * 1024 ** (["ki", "Mi", "Gi", "Ti", "Pi"].index(name[:n]) + 1)
    raise NA


@func("CONVERT", "number, from_unit, to_unit", "math")
def _convert(x, a, b):
    x, a, b = number(x), text(a), text(b)
    if a in _HEAT or b in _HEAT:
        _need(a in _HEAT and b in _HEAT, NA)
        k = x * _HEAT[a][0] + _HEAT[a][1]
        return (k - _HEAT[b][1]) / _HEAT[b][0]
    (ka, va), (kb, vb) = _unit(a), _unit(b)
    _need(ka == kb, NA)
    return x * va / vb


_new("""BINOM.DIST BINOM.INV POISSON.DIST EXPON.DIST WEIBULL.DIST GAMMA.DIST GAMMA.INV GAMMALN.PRECISE BETA.INV CHISQ.DIST.RT CHISQ.INV.RT
CHISQ.DIST CHISQ.INV CHISQ.TEST T.INV.2T T.DIST T.DIST.2T T.DIST.RT T.INV F.DIST.RT F.INV.RT F.INV F.TEST T.TEST Z.TEST CONFIDENCE.NORM
CONFIDENCE.T LOGNORM.INV ERFC.PRECISE ERF.PRECISE PERCENTRANK.INC MUNIT IMTAN IMSINH IMCOSH""")

RU = """MMULT МУМНОЖ|MINVERSE МОБР|MDETERM МОПРЕД|SUMXMY2 СУММКВРАЗН|SUMX2MY2 СУММРАЗНКВ|SUMX2PY2 СУММСУММКВ|SERIESSUM РЯД.СУММ
MULTINOMIAL МУЛЬТИНОМ|FACTDOUBLE ДВФАКТР|SQRTPI КОРЕНЬПИ|DSUM БДСУММ|DCOUNT БСЧЁТ|DCOUNTA БСЧЁТА|DAVERAGE ДСРЗНАЧ|DMAX ДМАКС|DMIN ДМИН
DPRODUCT БДПРОИЗВЕД|DSTDEV ДСТАНДОТКЛ|DSTDEVP ДСТАНДОТКЛП|DVAR БДДИСП|DVARP БДДИСПП|DGET БИЗВЛЕЧЬ|TREND ТЕНДЕНЦИЯ|GROWTH РОСТ|LINEST ЛИНЕЙН
LOGEST ЛГРФПРИБЛ|FREQUENCY ЧАСТОТА|BINOMDIST БИНОМРАСП|POISSON ПУАССОН|EXPONDIST ЭКСПРАСП|WEIBULL ВЕЙБУЛЛ|GAMMADIST ГАММАРАСП|GAMMAINV ГАММАОБР
GAMMALN ГАММАНЛОГ|BETADIST БЕТАРАСП|BETAINV БЕТАОБР|CHIDIST ХИ2РАСП|CHIINV ХИ2ОБР|CHITEST ХИ2ТЕСТ|TDIST СТЬЮДРАСП|TINV СТЬЮДРАСПОБР|TTEST ТТЕСТ
FDIST FРАСП|FINV FРАСПОБР|FTEST ФТЕСТ|CONFIDENCE ДОВЕРИТ|LOGNORMDIST ЛОГНОРМРАСП|LOGINV ЛОГНОРМОБР|FISHER ФИШЕР|FISHERINV ФИШЕРОБР|ERF ФОШ
ERFC ДФОШ|KURT ЭКСЦЕСС|SKEW СКОС|STDEVA СТАНДОТКЛОНА|STDEVPA СТАНДОТКЛОНПА|VARA ДИСПА|VARPA ДИСПРА|TRIMMEAN УРЕЗСРЕДНЕЕ|PERCENTRANK ПРОЦЕНТРАНГ
PROB ВЕРОЯТНОСТЬ|STEYX СТОШYX|HYPGEOMDIST ГИПЕРГЕОМЕТ|NEGBINOMDIST ОТРБИНОМРАСП|CRITBINOM КРИТБИНОМ|ERROR.TYPE ТИП.ОШИБКИ|ISREF ЕССЫЛКА
AREAS ОБЛАСТИ|INFO ИНФОРМ|MIRR МВСД|FVSCHEDULE БЗРАСПИС|DB ФУО|VDB ПУО|CUMIPMT ОБЩПЛАТ|CUMPRINC ОБЩДОХОД|DOLLARDE РУБЛЬ.ДЕС|DOLLARFR РУБЛЬ.ДРОБЬ
PRICE ЦЕНА|YIELD ДОХОД|DURATION ДЛИТ|MDURATION МДЛИТ|ACCRINT НАКОПДОХОД|DISC СКИДКА|INTRATE ИНОРМА|RECEIVED ПОЛУЧЕНО|COMPLEX КОМПЛЕКСН
IMABS МНИМ.ABS|IMAGINARY МНИМ.ЧАСТЬ|IMREAL МНИМ.ВЕЩ|IMSUM МНИМ.СУММ|IMSUB МНИМ.РАЗН|IMPRODUCT МНИМ.ПРОИЗВЕД|IMDIV МНИМ.ДЕЛ|IMSQRT МНИМ.КОРЕНЬ
IMEXP МНИМ.EXP|IMLN МНИМ.LN|IMPOWER МНИМ.СТЕПЕНЬ|IMSIN МНИМ.SIN|IMCOS МНИМ.COS|IMARGUMENT МНИМ.АРГУМЕНТ|IMCONJUGATE МНИМ.СОПРЯЖ|CONVERT ПРЕОБР
BESSELI БЕССЕЛЬ.I|BESSELJ БЕССЕЛЬ.J|BESSELK БЕССЕЛЬ.K|BESSELY БЕССЕЛЬ.Y|DELTA ДЕЛЬТА|GESTEP ПОРОГ"""
FR = """MMULT PRODUITMAT|MINVERSE INVERSEMAT|MDETERM DETERMAT|SUMXMY2 SOMME.XMY2|SUMX2MY2 SOMME.X2MY2|SUMX2PY2 SOMME.X2PY2|DSUM BDSOMME
DCOUNT BDNB|DCOUNTA BDNBVAL|DAVERAGE BDMOYENNE|DMAX BDMAX|DMIN BDMIN|DPRODUCT BDPRODUIT|DGET BDLIRE|TREND TENDANCE|GROWTH CROISSANCE
LINEST DROITEREG|LOGEST LOGREG|FREQUENCY FREQUENCE|BINOMDIST LOI.BINOMIALE|POISSON LOI.POISSON|EXPONDIST LOI.EXPONENTIELLE|WEIBULL LOI.WEIBULL
GAMMADIST LOI.GAMMA|TDIST LOI.STUDENT|TTEST TEST.STUDENT|FDIST LOI.F|CHIDIST LOI.KHIDEUX|CHITEST TEST.KHIDEUX|CONFIDENCE INTERVALLE.CONFIANCE
KURT KURTOSIS|SKEW COEFFICIENT.ASYMETRIE|TRIMMEAN MOYENNE.REDUITE|PERCENTRANK RANG.POURCENTAGE|PROB PROBABILITE|ERROR.TYPE TYPE.ERREUR
AREAS ZONES|MIRR TRIM|PRICE PRIX.TITRE|YIELD RENDEMENT.TITRE|DURATION DUREE|COMPLEX COMPLEXE|CONVERT CONVERT|FACTDOUBLE FACTDOUBLE"""
