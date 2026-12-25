"""Formulas: reading them, moving their references, calculating.

Formulas are kept as Excel writes them into files: English names, commas between arguments, points
in numbers. What the person sees may be in another language, see localize() and delocalize().
"""

import re
from functools import lru_cache

MAX_ROWS, MAX_COLS = 1048576, 16384


class XlError(Exception):
    """An error value such as #DIV/0!. It is raised while calculating and kept in cells."""

    def __init__(self, code):
        super().__init__(code)
        self.code = code

    def __eq__(self, other):
        return isinstance(other, XlError) and other.code == self.code

    def __hash__(self):
        return hash(self.code)

    def __repr__(self):
        return self.code


DIV0, NA, NAME, NUM, REF, VALUE, NULL = map(XlError, (
    "#DIV/0!", "#N/A", "#NAME?", "#NUM!", "#REF!", "#VALUE!", "#NULL!"))
CIRC = XlError("#CIRC!")
ERRORS = {e.code: e for e in (DIV0, NA, NAME, NUM, REF, VALUE, NULL, CIRC)}


class FormulaError(ValueError):
    """The formula cannot be read; pos is where."""

    def __init__(self, text, pos=0):
        super().__init__(text)
        self.pos = pos


# ---------------------------------------------------------------- names of cells
@lru_cache(maxsize=20000)
def col_name(c):
    s = ""
    c += 1
    while c:
        c, r = divmod(c - 1, 26)
        s = chr(65 + r) + s
    return s


@lru_cache(maxsize=20000)
def col_index(name):
    n = 0
    for ch in name.upper():
        n = n * 26 + ord(ch) - 64
    return n - 1


def cell_name(r, c):
    return "%s%d" % (col_name(c), r + 1)


def range_name(r1, c1, r2, c2):
    return cell_name(r1, c1) if (r1, c1) == (r2, c2) else cell_name(r1, c1) + ":" + cell_name(r2, c2)


_CELL = re.compile(r"\$?([A-Za-z]{1,3})\$?(\d{1,7})$")


def parse_cell(text):
    """"B3" -> (2, 1), or None."""
    m = _CELL.match(text.strip())
    if not m:
        return None
    r, c = int(m.group(2)) - 1, col_index(m.group(1))
    return (r, c) if 0 <= r < MAX_ROWS and c < MAX_COLS else None


def parse_range(text):
    """"A1:B5" or "A1" -> (r1, c1, r2, c2), or None. Also A:C and 1:5."""
    a, _colon, b = text.replace("$", "").strip().partition(":")
    m, n = re.match(r"[A-Za-z]{1,3}$", a), re.match(r"[A-Za-z]{1,3}$", b)
    if m and n:
        c = sorted((col_index(a), col_index(b)))
        return (0, c[0], MAX_ROWS - 1, c[1]) if c[1] < MAX_COLS else None
    if a.isdigit() and b.isdigit():
        r = sorted((int(a) - 1, int(b) - 1))
        return (r[0], 0, r[1], MAX_COLS - 1) if 0 <= r[0] and r[1] < MAX_ROWS else None
    p, q = parse_cell(a), parse_cell(b or a)
    if not p or not q:
        return None
    return min(p[0], q[0]), min(p[1], q[1]), max(p[0], q[0]), max(p[1], q[1])


def quote_sheet(name):
    if re.match(r"[^\W\d]\w*$", name) and not _CELL.match(name) and not re.match(r"[rRcC]\d*$", name):
        return name
    return "'" + name.replace("'", "''") + "'"


# ---------------------------------------------------------------- tokens
_SHEET = r"(?:'(?:[^']|'')+'|[^\W\d][\w.]*)!"
_REFPART = r"\$?[A-Za-z]{1,3}\$?\d{1,7}"
_TOKENS = r"""
    (?P<space>[ \t\r\n\u00a0]+)
  | (?P<str>"(?:[^"]|"")*")
  | (?P<err>\#(?:DIV/0!|N/A|NAME\?|NUM!|REF!|VALUE!|NULL!|CIRC!))
  | (?P<link>(?:'[^'\[\]]*\[[^'\[\]]*\](?:[^']|'')*'|\[\d+\][\w.]*)!(?:%(ref)s(?::%(ref)s)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}
        |\$?\d+:\$?\d+|\#REF!|[^\W\d][\w.]*))
  | (?P<deep>(?:'[^':]+:[^':]+'|[^\W\d][\w.]*:[^\W\d][\w.]*)!%(ref)s(?::%(ref)s)?(?![\w(.]))
  | (?P<ref>(?:%(sheet)s)?(?:%(ref)s(?::%(ref)s)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)(?![\w(.]))
  | (?P<badref>(?:%(sheet)s)\#REF!)
  | (?P<num>%(num)s)
  | (?P<func>[^\W\d][\w.]*(?=\s*\())
  | (?P<name>[^\W\d][\w.?]*|\\\w+)
  | (?P<op><=|>=|<>|[-+*/^&=<>%%(){},;:\\])
"""


def _compile(num):
    return re.compile(_TOKENS % {"sheet": _SHEET, "ref": _REFPART, "num": num}, re.X)


_RE = _compile(r"(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?")
_RE_COMMA = _compile(r"(?:\d+(?:[.,]\d+)?|\.\d+)(?:[eE][-+]?\d+)?")


def tokens(text, comma=False):
    """[(kind, text, position)] of a formula without its "="."""
    out, i = [], 0
    rx = _RE_COMMA if comma else _RE
    while i < len(text):
        m = rx.match(text, i)
        if not m:
            raise FormulaError("unexpected character: " + text[i], i)
        out.append((m.lastgroup, m.group(), i))
        i = m.end()
    return out


def _split_ref(text):
    """"'My sheet'!$A$1:B2" -> (sheet or None, "$A$1:B2")"""
    if "!" not in text:
        return None, text
    sheet, _x, ref = text.rpartition("!")
    if sheet.startswith("'"):
        sheet = sheet[1:-1].replace("''", "'")
    return sheet, ref


# ---------------------------------------------------------------- parser
_PRIORITY = {"=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5}


_PLACES = ("cell", "range", "name", "call", "join", "cross")       # what can be a reference


class _Parser:
    def __init__(self, text):
        self.toks = [t for t in tokens(text) if t[0] != "space"]
        self.i = 0
        self.end = len(text)

    def peek(self):
        return self.toks[self.i] if self.i < len(self.toks) else ("end", "", self.end)

    def next(self):
        t = self.peek()
        self.i += 1
        return t

    def expect(self, op):
        t = self.next()
        if t[1] != op or t[0] != "op":
            raise FormulaError("expected " + op, t[2])

    def expr(self, level=0):
        left = self.unary()
        while True:
            kind, op, _pos = self.peek()
            if kind != "op" or _PRIORITY.get(op, 0) <= level:
                return left
            self.next()
            left = ("bin", op, left, self.expr(_PRIORITY[op]))

    def unary(self):
        kind, op, _pos = self.peek()
        if kind == "op" and op in "+-":
            self.next()
            node = self.unary()     # Excel: -2^2 is 4, the sign goes first
            return ("neg", node) if op == "-" else node
        node = self.atom()
        while True:                 # A1:INDEX(...) and A1:B9 B2:C3
            kind, op, _pos = self.peek()
            if (kind, op) == ("op", ":") and node[0] in _PLACES:
                self.next()
                node = ("join", node, self.atom())
            elif node[0] in _PLACES and kind in ("ref", "name", "func"):
                node = ("cross", node, self.atom())
            else:
                break
        while self.peek()[:2] == ("op", "%"):
            self.next()
            node = ("pct", node)
        return node

    def atom(self):
        kind, s, pos = self.next()
        if kind == "num":
            v = float(s)
            return ("val", int(v) if s.isdigit() and v < 1e15 else v)
        if kind == "str":
            return "val", s[1:-1].replace('""', '"')
        if kind == "err":
            return "val", ERRORS[s]
        if kind == "badref":
            return "val", REF
        if kind == "ref":
            return self.ref(s, pos)
        if kind == "link":
            return ("link",)            # a cell of another file
        if kind == "deep":
            sheets, _x, ref = s.rpartition("!")
            first, _x, last = sheets.strip("'").partition(":")
            return ("deep", first, last) + self.ref(ref + (":" + ref if ":" not in ref else ""), pos)[2:]
        if kind == "func":
            return self.call(s)
        if kind == "name":
            up = s.upper()
            if up in ("TRUE", "FALSE"):
                return "val", up == "TRUE"
            return "name", s
        if s == "(":
            node = self.expr()
            if self.peek()[1] in (",", ";"):        # (A1:A3,C1:C3): several areas
                nodes = [node]
                while self.peek()[1] in (",", ";"):
                    self.next()
                    nodes.append(self.expr())
                node = ("union", nodes)
            self.expect(")")
            return node
        if s == "{":
            return self.array()
        raise FormulaError("something is missing", pos)

    def ref(self, s, pos):
        sheet, ref = _split_ref(s)
        area = parse_range(ref)
        if area is None:
            raise FormulaError("no such cell: " + ref, pos)
        if ":" in ref:
            return ("range", sheet) + area
        return "cell", sheet, area[0], area[1]

    def call(self, name):
        name = name.upper()
        for prefix in ("_XLFN.", "_XLWS."):
            if name.startswith(prefix):
                name = name[len(prefix):]
        self.expect("(")
        args = []
        if self.peek()[1] == ")":
            self.next()
            return "call", name, args
        while True:
            if self.peek()[1] in (",", ";", ")"):
                args.append(None)
            else:
                args.append(self.expr())
            kind, op, pos = self.next()
            if op == ")" and kind == "op":
                return "call", name, args
            if op not in (",", ";") or kind != "op":
                raise FormulaError("expected )", pos)

    def array(self):
        rows = [[]]
        while True:
            sign = 1
            while self.peek()[1] in ("-", "+"):
                sign = -sign if self.next()[1] == "-" else sign
            node = self.atom()
            if node[0] != "val":
                raise FormulaError("only values can be in { }", self.peek()[2])
            rows[-1].append(-node[1] if sign < 0 else node[1])
            _k, op, pos = self.next()
            if op == ";":
                rows.append([])
            elif op == "}":
                if len({len(r) for r in rows}) > 1:
                    raise FormulaError("rows of different length", pos)
                return "val", Arr(rows)
            elif op not in (",", "\\"):
                raise FormulaError("expected }", pos)


@lru_cache(maxsize=50000)
def parse(text):
    """The tree of a formula ("=..." or without the sign). Raises FormulaError."""
    p = _Parser(text[1:] if text.startswith("=") else text)
    if not p.toks:
        raise FormulaError("empty formula")
    try:
        node = p.expr()
    except RecursionError:
        raise FormulaError("the formula is too deep")
    kind, s, pos = p.peek()
    if kind != "end":
        raise FormulaError("unexpected: " + s, pos)
    return node


# ---------------------------------------------------------------- moving references
_PART = re.compile(r"(\$?)([A-Za-z]{1,3})?(\$?)(\d+)?$")


def _rewrite(text, change):
    """change(sheet, parts) gets [(abs col, col or None, abs row, row or None)] of every
    reference and returns new parts, None for #REF!, or the same object to leave it alone."""
    if not text.startswith("="):
        return text
    try:
        toks = tokens(text[1:])
    except FormulaError:
        return text
    out = ["="]
    for kind, s, _pos in toks:
        if kind == "ref":
            sheet, ref = _split_ref(s)
            parts = []
            for p in ref.split(":"):
                ca, c, ra, r = _PART.match(p).groups()
                if c is None and ra == "":      # "$5" matches the first dollar
                    ca, ra = "", ca
                parts.append((ca, None if c is None else col_index(c), ra, None if r is None else int(r) - 1))
            new = change(sheet, parts)
            if new is not parts:
                head = s[:s.rindex("!") + 1] if "!" in s else ""
                s = head + ("#REF!" if new is None else ":".join(
                    "%s%s%s%s" % (ca, "" if c is None else col_name(c), ra, "" if r is None else r + 1)
                    for ca, c, ra, r in new))
        out.append(s)
    return "".join(out)


def shift(text, dr, dc):
    """References of a formula copied dr rows down and dc columns to the right."""
    def change(_sheet, parts):
        out = []
        for ca, c, ra, r in parts:
            if c is not None and not ca:
                c += dc
            if r is not None and not ra:
                r += dr
            if c is not None and not 0 <= c < MAX_COLS or r is not None and not 0 <= r < MAX_ROWS:
                return None
            out.append((ca, c, ra, r))
        return out
    return _rewrite(text, change)


def _slide(lo, hi, at, n):
    """Where the lines lo..hi are after inserting n lines at "at" (n < 0: deleting). None: gone."""
    if n >= 0:
        return (lo + n if lo >= at else lo), (hi + n if hi >= at else hi)
    end = at - n
    if lo >= at and hi < end:
        return None
    lo2 = lo if lo < at else at if lo < end else lo + n
    hi2 = hi if hi < at else at - 1 if hi < end else hi + n
    return lo2, hi2


def insert_lines(text, home, sheet, rows, at, n):
    """The formula, written in the sheet "home", after lines were inserted into "sheet"."""
    limit = MAX_ROWS if rows else MAX_COLS

    def change(where, parts):
        if (where if where is not None else home).lower() != sheet.lower():
            return parts
        k = 3 if rows else 1
        vals = [p[k] for p in parts]
        if vals[0] is None:
            return parts
        lo, hi = min(vals), max(vals)
        new = _slide(lo, hi, at, n)
        if new is None or new[0] >= limit:
            return None
        new = new[0], min(new[1], limit - 1)
        if new == (lo, hi):
            return parts
        order = new if vals[0] <= vals[-1] else new[::-1]
        out = []
        for p, v in zip(parts, order):
            p = list(p)
            p[k] = v
            out.append(tuple(p))
        return out
    return _rewrite(text, change)


def move_block(text, home, sheet, area, dr, dc, target=None):
    """The formula after the cells of "area" were cut and pasted elsewhere."""
    r1, c1, r2, c2 = area

    def change(where, parts):
        if (where if where is not None else home).lower() != sheet.lower():
            return parts
        if any(p[1] is None or p[3] is None or not (r1 <= p[3] <= r2 and c1 <= p[1] <= c2) for p in parts):
            return parts
        return [(ca, c + dc, ra, r + dr) for ca, c, ra, r in parts]
    return _rewrite(text, change)


def rename_sheet(text, old, new):
    """new None: the sheet was deleted."""
    if not text.startswith("=") or old.lower() not in text.lower().replace("''", "'"):
        return text
    try:
        toks = tokens(text[1:])
    except FormulaError:
        return text
    out = ["="]
    for kind, s, _pos in toks:
        if kind == "ref" and "!" in s:
            sheet, ref = _split_ref(s)
            if sheet.lower() == old.lower():
                s = "#REF!" if new is None else quote_sheet(new) + "!" + ref
        out.append(s)
    return "".join(out)


def cycle_dollars(text, pos):
    """F4 while editing: A1 -> $A$1 -> A$1 -> $A1 -> A1. Return (text, new position)."""
    if not text.startswith("="):
        return text, pos
    for m in re.finditer(r"(?<![\w$])(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\w(])", text):
        if m.start() <= pos <= m.end():
            nxt = {("", ""): ("$", "$"), ("$", "$"): ("", "$"), ("", "$"): ("$", ""), ("$", ""): ("", "")}
            a, b = nxt[m.group(1), m.group(3)]
            new = a + m.group(2) + b + m.group(4)
            return text[:m.start()] + new + text[m.end():], m.start() + len(new)
    return text, pos


# ---------------------------------------------------------------- other languages
def localize(text, names, comma):
    """An English formula as the person sees it. names: {English: local}."""
    if not text.startswith("=") or not (names or comma):
        return text
    try:
        toks = tokens(text[1:])
    except FormulaError:
        return text
    out = ["="]
    depth = 0
    for kind, s, _pos in toks:
        if kind == "func":
            s = names.get(s.upper(), s)
        elif kind == "name" and s.upper() in ("TRUE", "FALSE"):
            s = names.get(s.upper(), s)
        elif comma and kind == "num":
            s = s.replace(".", ",")
        elif kind == "op":
            depth += {"{": 1, "}": -1}.get(s, 0)
            if s == "," and comma:
                s = "\\" if depth else ";"
        out.append(s)
    return "".join(out)


def delocalize(text, names, comma):
    """What a person typed as Excel would write it into a file. names: {local: English}.
    English names and separators are understood too."""
    if not text.startswith("="):
        return text
    toks = tokens(text[1:], comma)
    out = ["="]
    depth = 0
    for kind, s, _pos in toks:
        up = s.upper()
        if kind == "func":
            s = names.get(up, up)
        elif kind == "name" and (up in ("TRUE", "FALSE") or names.get(up) in ("TRUE", "FALSE")):
            s = names.get(up, up)
        elif kind == "ref":
            head, bang, ref = s.rpartition("!")
            s = head + bang + ref.upper()
        elif kind == "num":
            s = s.replace(",", ".")
        elif kind == "op":
            depth += {"{": 1, "}": -1}.get(s, 0)
            if s == ";" and not depth:
                s = ","
            elif s == "\\" and depth:
                s = ","
        out.append(s)
    return "".join(out)


# ---------------------------------------------------------------- values
class Arr:
    """A rectangle of values."""

    def __init__(self, rows):
        self.rows = rows

    @property
    def height(self):
        return len(self.rows)

    @property
    def width(self):
        return len(self.rows[0]) if self.rows else 0

    def flat(self):
        for row in self.rows:
            yield from row

    def first(self):
        return self.rows[0][0] if self.rows and self.rows[0] else None


class Area(Arr):
    """Cells of a sheet. Values are taken only when they are needed."""

    def __init__(self, engine, sheet, r1, c1, r2, c2):
        self.engine, self.sheet = engine, sheet
        self.r1, self.c1, self.r2, self.c2 = r1, c1, r2, c2
        self._rows = None

    height = property(lambda self: self.r2 - self.r1 + 1)
    width = property(lambda self: self.c2 - self.c1 + 1)

    def used(self):
        """The part that can have values."""
        h, w = self.sheet.size()
        return self.r1, self.c1, min(self.r2, h - 1), min(self.c2, w - 1)

    @property
    def rows(self):
        if self._rows is None:
            r1, c1, r2, c2 = self.used()
            get = self.engine.value
            self._rows = [[get(self.sheet, r, c) for c in range(c1, max(c2, c1) + 1)]
                          for r in range(r1, max(r2, r1) + 1)]
        return self._rows

    def flat(self):
        if self._rows is None:
            r1, c1, r2, c2 = self.used()
            cells = self.sheet.cells
            if (r2 - r1 + 1) * max(0, c2 - c1 + 1) > 4 * len(cells) + 64:   # mostly empty
                get = self.engine.value
                for r, c in sorted(k for k in cells if r1 <= k[0] <= r2 and c1 <= k[1] <= c2):
                    yield get(self.sheet, r, c)
                return
        yield from super().flat()

    def at(self, i, j):
        return self.engine.value(self.sheet, self.r1 + i, self.c1 + j)

    def first(self):
        return self.at(0, 0)


def number(v):
    """A value as a number, as + and * see it."""
    if type(v) is float or type(v) is int:
        return v
    if v is None:
        return 0
    if isinstance(v, bool):
        return int(v)
    if isinstance(v, XlError):
        raise v
    if isinstance(v, Arr):
        return number(v.first())
    if isinstance(v, str):
        from .numfmt import parse_input
        n = parse_input(v)[0] if v.strip() else None
        if n is not None and not isinstance(n, (str, bool)):
            return n
    raise VALUE


def text(v):
    if isinstance(v, str):
        return v
    if v is None:
        return ""
    if isinstance(v, XlError):
        raise v
    if isinstance(v, Arr):
        return text(v.first())
    from .numfmt import bool_text, precise
    if isinstance(v, bool):
        return bool_text(v)
    return precise(float("%.15g" % v) if isinstance(v, float) else v)


def boolean(v):
    if isinstance(v, bool):
        return v
    if isinstance(v, str):
        from .numfmt import FALSE_WORDS, TRUE_WORDS
        if v.upper() in TRUE_WORDS:
            return True
        if v.upper() in FALSE_WORDS:
            return False
        raise VALUE
    return bool(number(v))


def order(v):
    """Numbers before texts before TRUE and FALSE, letters in any case."""
    if isinstance(v, bool):
        return 2, v
    if isinstance(v, str):
        return 1, v.lower()
    return 0, 0 if v is None else v


def compare(a, b):
    """-1, 0 or 1 as in Excel."""
    for v in (a, b):
        if isinstance(v, XlError):
            raise v
    if a is None:
        a = "" if isinstance(b, str) else False if isinstance(b, bool) else 0
    if b is None:
        b = "" if isinstance(a, str) else False if isinstance(a, bool) else 0
    x, y = order(a), order(b)
    if x[0] == 0 and y[0] == 0 and x != y and abs(x[1] - y[1]) <= 1e-15 * max(abs(x[1]), abs(y[1])):
        return 0
    return (x > y) - (x < y)


def _apply(op, a, b):
    if op in ("+", "-", "*", "/", "^"):
        a, b = number(a), number(b)
        try:
            if op == "+":
                v = a + b
            elif op == "-":
                v = a - b
            elif op == "*":
                v = a * b
            elif op == "/":
                v = a / b
            else:
                if a == 0 and b == 0:
                    raise NUM
                v = float(a) ** b
        except ZeroDivisionError:
            raise DIV0
        except OverflowError:
            raise NUM
        if op in "+-" and isinstance(v, float) and v and abs(v) < 1e-15 * max(abs(a), abs(b)):
            return 0            # 0.1+0.2-0.3, as in Excel
        return finite(v)
    if op == "&":
        return text(a) + text(b)
    r = compare(a, b)
    return {"=": r == 0, "<>": r != 0, "<": r < 0, ">": r > 0, "<=": r <= 0, ">=": r >= 0}[op]


def finite(v):
    if isinstance(v, complex) or v != v or v in (float("inf"), float("-inf")):
        raise NUM
    if type(v) is int and not -10 ** 15 < v < 10 ** 15:
        try:
            return float(v)
        except OverflowError:
            raise NUM
    return v


def broadcast(fn, *args):
    """fn for every element if one of the arguments is an array."""
    arrays = [a for a in args if isinstance(a, Arr)]
    if not arrays:
        return fn(*args)
    h, w = max(a.height for a in arrays), max(a.width for a in arrays)
    if h * w > 2000000:
        h = min(h, max(len(a.rows) for a in arrays))
        w = min(w, max(len(a.rows[0]) for a in arrays))

    def pick(a, i, j):
        if not isinstance(a, Arr):
            return a
        i, j = (0 if a.height == 1 else i), (0 if a.width == 1 else j)
        rows = a.rows
        if i < len(rows) and j < len(rows[i]):
            return rows[i][j]
        return None if i < a.height and j < a.width else NA

    def one(i, j):
        try:
            return fn(*[pick(a, i, j) for a in args])
        except XlError as e:
            return e
    return Arr([[one(i, j) for j in range(w)] for i in range(h)])


# ---------------------------------------------------------------- calculation
class _Later(BaseException):
    """Not an error: this cell (key, formula) has to be calculated before."""


class Engine:
    """Calculates cells when somebody looks at them and remembers the answers until the
    workbook changes. workbook: find(name), names; sheet: cells {(row, col): cell with .v}."""

    def __init__(self, workbook):
        self.book = workbook
        self.cache = {}
        self.busy = set()           # cells that wait for others: to need one of these is a circle
        self.depth = 0
        self.where = []             # cells being calculated, the last one is the current

    def clear(self):
        self.cache.clear()

    def value(self, sheet, r, c):
        cell = sheet.cells.get((r, c))
        if cell is None:
            return None
        v = cell.v
        if type(v) is not str or v[:1] != "=" or len(v) < 2 or cell.text:
            return v
        key = sheet, r, c
        cache = self.cache
        if key in cache:
            return cache[key]
        if key in self.busy:
            raise CIRC
        if self.busy:               # asked for from inside of another formula
            if self.depth >= 25:
                raise _Later(key, v)
            self.depth += 1
            try:
                return self._calculate(key, v)
            finally:
                self.depth -= 1
        return self._deep(key, v)

    def _deep(self, key, v):
        """Long chains (a running total of 100 000 lines) must not depend on Python's recursion. When a
        chain gets long, the cell at its end is calculated first and then the waiting ones once more."""
        waiting = [(key, v)]
        cache = self.cache
        while waiting:
            key, v = waiting[-1]
            self.depth = 0
            try:
                if key not in cache:
                    self._calculate(key, v)
                waiting.pop()
            except _Later as later:
                self.busy.add(key)
                waiting.append(later.args)
            except RecursionError:
                cache[key] = CIRC
            if waiting:
                self.busy.discard(waiting[-1][0])
        return cache[key]

    def _calculate(self, key, v):
        sheet, r, c = key
        self.busy.add(key)
        self.where.append(key)
        try:
            res = self._single(parse(v), sheet, r, c)
            if res is None:
                res = 0
        except XlError as e:
            e.__traceback__ = e.__context__ = None      # the same object is raised again and again
            res = e if e not in (NAME, REF) else self._known(sheet, r, c, v, e)
        except FormulaError:
            res = self._known(sheet, r, c, v, NAME)
        finally:
            self.where.pop()
            self.busy.discard(key)
        self.cache[key] = res
        return res

    @staticmethod
    def _known(sheet, r, c, formula, error):
        """What we cannot calculate has the answer that was in the file."""
        kept = getattr(sheet, "known", {}).get((r, c))
        return kept[1] if kept is not None and kept[0] == formula else error

    @staticmethod
    def _one_of(res, r, c):
        """=A1:A5 in row 3 means A3, as before dynamic arrays."""
        if isinstance(res, Area) and (res.height > 1 or res.width > 1):
            if res.width == 1 and res.r1 <= r <= res.r2:
                return res.at(r - res.r1, 0)
            if res.height == 1 and res.c1 <= c <= res.c2:
                return res.at(0, c - res.c1)
        return res.first()

    def _single(self, node, sheet, r, c, inside=False):
        """The value of a formula in one cell. A range where one value is needed (=A:A&"!", =LEN(A1:A9))
        means its cell in the same row or column: files are full of whole columns in such places."""
        kind = node[0]
        if kind == "bin":
            return _apply(node[1], self._single(node[2], sheet, r, c, True), self._single(node[3], sheet, r, c, True))
        if kind == "neg":
            return -number(self._single(node[1], sheet, r, c, True))
        if kind == "pct":
            return number(self._single(node[1], sheet, r, c, True)) / 100
        if kind == "call":
            from .functions import FUNCS
            f = FUNCS.get(node[1])
            if f is not None and not f.lazy and not f.refs and any(a is not None and a[0] in ("range", "name") for a in node[2]):
                node = kind, node[1], [("val", self._single(a, sheet, r, c, True)) if a is not None and a[0] in ("range", "name") else a for a in node[2]]
        res = self.ev(node, sheet)
        if inside and isinstance(res, Area) and not (res.height == 1 and (res.width == 1 or res.c1 <= c <= res.c2)
                                                     or res.width == 1 and res.r1 <= r <= res.r2):
            raise VALUE
        return self._one_of(res, r, c) if isinstance(res, Arr) else res

    # ------------------------------------------------------------ the tree
    def ev(self, node, sheet):
        kind = node[0]
        if kind == "val":
            v = node[1]
            if isinstance(v, XlError):
                raise v
            return v
        if kind == "cell":
            s = self._sheet(node[1], sheet)
            v = self.value(s, node[2], node[3])
            if isinstance(v, XlError):
                raise v
            return v
        if kind == "bin":
            a, b = self.ev(node[2], sheet), self.ev(node[3], sheet)
            if isinstance(a, Arr) or isinstance(b, Arr):
                return broadcast(lambda x, y: _apply(node[1], x, y), a, b)
            return _apply(node[1], a, b)
        if kind == "call":
            return self.call(node[1], node[2], sheet)
        if kind == "range":
            return Area(self, self._sheet(node[1], sheet), *node[2:])
        if kind == "neg":
            return broadcast(lambda x: -number(x), self.ev(node[1], sheet))
        if kind == "pct":
            return broadcast(lambda x: number(x) / 100, self.ev(node[1], sheet))
        if kind == "name":
            return self._name(node[1], sheet)
        if kind in ("join", "cross"):
            return self._two(kind, self.ref(node[1], sheet), self.ref(node[2], sheet))
        if kind == "deep":
            names = [x.name.lower() for x in self.book.sheets]
            try:
                i, j = sorted((names.index(node[1].lower()), names.index(node[2].lower())))
            except ValueError:
                raise REF
            return Arr([[v for x in self.book.sheets[i:j + 1] for v in Area(self, x, *node[3:]).flat()]])
        if kind == "link":
            raise REF
        if kind == "union":
            return Arr([[v for n in node[1] for v in self._flat(self.ref(n, sheet))]])
        raise VALUE

    def _two(self, kind, a, b):
        """The range from one place to another, or what two ranges have in common."""
        if not isinstance(a, Area) or not isinstance(b, Area) or a.sheet is not b.sheet:
            raise VALUE
        if kind == "join":
            return Area(self, a.sheet, min(a.r1, b.r1), min(a.c1, b.c1), max(a.r2, b.r2), max(a.c2, b.c2))
        r1, c1, r2, c2 = max(a.r1, b.r1), max(a.c1, b.c1), min(a.r2, b.r2), min(a.c2, b.c2)
        if r1 > r2 or c1 > c2:
            raise NULL
        return Area(self, a.sheet, r1, c1, r2, c2)

    @staticmethod
    def _flat(v):
        return v.flat() if isinstance(v, Arr) else [v]

    def _sheet(self, name, current):
        if name is None:
            return current
        s = self.book.find(name)
        if s is None:
            raise REF
        return s

    def _name(self, name, sheet):
        target = self.book.names.get(name.lower())
        if target is None:
            raise NAME
        try:
            return self.ref(parse(target), sheet)
        except FormulaError:
            raise NAME

    def ref(self, node, sheet):
        """Like ev(), but a cell stays a reference, for functions such as ROW and SUM."""
        if node[0] == "cell":
            s = self._sheet(node[1], sheet)
            return Area(self, s, node[2], node[3], node[2], node[3])
        return self.ev(node, sheet)

    def call(self, name, args, sheet):
        from .functions import FUNCS
        f = FUNCS.get(name)
        if f is None:
            raise NAME
        if not f.low <= len(args) <= f.high:
            raise VALUE
        try:
            if f.lazy:
                return f.fn(self, sheet, *args)
            if f.refs:
                vals = [None if a is None else self.ref(a, sheet) for a in args]
                return f.fn(*vals)
            vals = [None if a is None else self.ev(a, sheet) for a in args]
            if any(isinstance(v, Arr) for v in vals):
                return broadcast(lambda *v: f.fn(*[_good(x) for x in v]), *vals)
            return f.fn(*vals)
        except (ZeroDivisionError, OverflowError):
            raise NUM
        except (ValueError, TypeError, IndexError, ArithmeticError):
            raise VALUE

    def evaluate(self, formula, sheet, r=0, c=0):
        """Calculate a formula that is not in a cell. Return a value or an XlError."""
        self.where.append((sheet, r, c))
        try:
            v = self.ev(parse(formula), sheet)
            return self._one_of(v, r, c) if isinstance(v, Arr) else v
        except XlError as e:
            return e
        except (FormulaError, RecursionError):
            return NAME
        finally:
            self.where.pop()


def _good(v):
    if isinstance(v, XlError):
        raise v
    return v
