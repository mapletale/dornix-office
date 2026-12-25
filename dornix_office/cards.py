"""The database: records with fields, kept in one JSON file; reading CSV, workbooks and dBase."""

import datetime
import json
import re
import struct

from ded.i18n import _

from . import numfmt
from .base import FileDoc, FormatError
from .dates import fmt_date, parse_date
from .formula import FormulaError, XlError, col_name, delocalize, localize, parse
from .functions import FROM_LOCAL
from .history import GONE
from .sheet import Cell, Workbook

TYPES = ("text", "memo", "number", "money", "date", "bool", "choice", "formula")
OPS = ("has", "=", "<>", "<", "<=", ">", ">=", "empty", "full")


def type_names():
    return {"text": _("text"), "memo": _("long text"), "number": _("number"), "money": _("money"), "date": _("date"),
            "bool": _("yes or no"), "choice": _("one of a list"), "formula": _("calculated")}


def op_names():
    return {"has": _("contains"), "=": "=", "<>": "≠", "<": "<", "<=": "≤", ">": ">", ">=": "≥",
            "empty": _("is empty"), "full": _("is not empty")}


class Field:
    """A column. Never changed in place: see copy()."""

    SLOTS = {"name": "", "type": "text", "choices": (), "formula": "", "digits": None, "width": 0, "hidden": False,
             "default": ""}
    __slots__ = tuple(SLOTS)

    def __init__(self, **kw):
        for k, v in self.SLOTS.items():
            setattr(self, k, kw.get(k, v))

    def copy(self, **kw):
        return Field(**dict({k: getattr(self, k) for k in self.SLOTS}, **kw))

    @property
    def numeric(self):
        return self.type in ("number", "money", "formula")

    @property
    def code(self):
        """Its number format."""
        if self.type == "money":
            return numfmt.currency_code(digits=2 if self.digits is None else self.digits)
        if self.digits is not None:
            return "#,##0" + ("." + "0" * self.digits if self.digits else "")
        return None

    def show(self, v):
        if v is None:
            return ""
        if isinstance(v, XlError):
            return v.code
        if isinstance(v, bool):
            return _("yes") if v else ""
        if isinstance(v, datetime.date):
            return fmt_date(v)
        if isinstance(v, (int, float)):
            return numfmt.show(v, self.code)[0]
        return str(v)

    def edit_text(self, v):
        """The value as it is typed."""
        if type(v) in (int, float):
            return numfmt.precise(v)
        return self.show(v)

    def read(self, text):
        """A typed value; ValueError with an explanation if it does not fit."""
        t = text.strip()
        if not t:
            return None
        if self.type in ("number", "money"):
            v, _fmt = numfmt.parse_input(t)
            if type(v) not in (int, float):
                raise ValueError(_("This is not a number: %s") % t)
            return v
        if self.type == "date":
            d = parse_date(t)
            if d is None:
                raise ValueError(_("This is not a date: %s") % t)
            return d
        if self.type == "bool":
            return yes(t)
        return text.rstrip() if self.type == "memo" else t


def yes(t):
    return t.strip().lower() in ("1", "yes", "y", "true", "x", "+", "да", "д", "истина", "oui", "o", "vrai", "✓", "v",
                                 _("yes").lower())


class Cards(FileDoc):
    EXT = ".dxdb"
    kind = "base"

    def __init__(self, path=None):
        super().__init__(path)
        self.fields = (Field(name=_("Name")),)
        self.records = {}           # number: tuple of values, one for every field
        self.filter = ()            # ((field name, operation, text), ...)
        self.any = False            # one condition is enough
        self.sorting = ()           # ((field name, is it descending), ...)
        self.queries = {}           # name: (filter, any, sorting)
        self.reports = {}           # name: dict, see report()
        self._last = 0
        self._shown = None
        self._book = None           # a hidden workbook that calculates the formulas
        self._in_book = {}

    # ================================================================ files
    def load(self, data, ext):
        if ext == ".dbf":
            heads, rows, kinds = read_dbf(data)
            self._from_rows(heads, rows, kinds)
        elif ext in (".csv", ".tsv", ".tab", ".xlsx", ".xlsm", ".ods"):
            self.load_table(data, ext)
        else:
            self._load_json(data)

    def _load_json(self, data):
        try:
            top = json.loads(data.decode("utf-8-sig"))
            if top["format"] != "dornix-database":
                raise ValueError
            if top.get("version", 1) > 1:
                raise FormatError(_("The file was made by a newer version of Dornix Office"))
            fields = []
            for f in top["fields"]:
                f = {k: v for k, v in f.items() if k in Field.SLOTS}
                f["choices"] = tuple(str(c) for c in f.get("choices", ()))
                if f.get("type") not in TYPES or not isinstance(f.get("name"), str):
                    raise ValueError
                fields.append(Field(**f))
            records = {}
            for i, r in enumerate(top["records"], 1):
                records[i] = tuple(_stored(f, v) for f, v in zip(fields, list(r) + [None] * (len(fields) - len(r))))
        except FormatError:
            raise
        except (ValueError, KeyError, TypeError, AttributeError):
            raise FormatError(_("This is not a database of Dornix Office, or it is damaged"))
        self.fields, self.records, self._last = tuple(fields) or self.fields, records, len(records)
        names = {f.name for f in self.fields}

        def tests(v):
            return tuple((n, op, str(t)) for n, op, t in v if n in names and op in OPS)

        def order(v):
            return tuple((n, bool(d)) for n, d in v if n in names)
        try:
            self.filter, self.any, self.sorting = tests(top.get("filter", ())), bool(top.get("any")), order(top.get("sort", ()))
            self.queries = {str(k): (tests(a), bool(b), order(c)) for k, (a, b, c) in top.get("queries", {}).items()}
            self.reports = {str(k): dict(v) for k, v in top.get("reports", {}).items()}
        except (ValueError, TypeError, AttributeError):
            pass
        self.changed()

    def dump(self, ext):
        def field(f):
            return {k: getattr(f, k) for k, v in Field.SLOTS.items() if getattr(f, k) != v or k in ("name", "type")}

        def value(v):
            return v.isoformat() if isinstance(v, datetime.date) else v
        top = {"format": "dornix-database", "version": 1, "fields": [field(f) for f in self.fields]}
        for k, v in (("filter", self.filter), ("any", self.any), ("sort", self.sorting), ("queries", self.queries),
                     ("reports", self.reports)):
            if v:
                top[k] = v
        head = json.dumps(top, ensure_ascii=False, indent=1)
        rows = ",\n".join("  " + json.dumps([value(v) for v in r], ensure_ascii=False) for r in self.records.values())
        text = head[:-2] + ",\n \"records\": [\n" + rows + "\n ]\n}\n"
        return text.encode("utf-8", "replace")

    def load_table(self, data, ext):
        """The first sheet of a workbook; the types of the fields are guessed."""
        book = Workbook(self.path)
        book.load(data, ext)
        s = next((s for s in book.sheets if s.cells), book.sheets[0])
        h, w = s.size()
        if not h:
            return
        area = (0, 0, h - 1, w - 1)
        heads = book.has_heads(s, area)
        names = [book.shown(s, 0, c)[0].strip() if heads else "" for c in range(w)]
        rows = []
        for r in range(1 if heads else 0, h):
            row = []
            for c in range(w):
                v = book.value(r, c, s)
                if type(v) in (int, float) and numfmt.is_date_code(s.style(r, c).fmt):
                    try:
                        d = numfmt.from_serial(v)
                        v = d.date() if v == int(v) and v >= 1 else book.shown(s, r, c)[0]
                    except ValueError:
                        v = str(v)
                elif isinstance(v, XlError):
                    v = v.code
                row.append(v)
            if any(v is not None and v != "" for v in row):
                rows.append(row)
        self._from_rows(names, rows)

    def _from_rows(self, names, rows, kinds=None):
        fields, seen = [], set()
        for c, name in enumerate(names):
            name = clean_name(name) or _("Field %d") % (c + 1)
            base, n = name, 1
            while name.lower() in seen:
                n += 1
                name = "%s %d" % (base, n)
            seen.add(name.lower())
            if kinds:
                fields.append(Field(name=name, type=kinds[c]))
                continue
            vals = [r[c] for r in rows if c < len(r) and r[c] not in (None, "")]
            kind, choices = "text", ()
            if vals and all(type(v) in (int, float) for v in vals):
                kind = "number"
            elif vals and all(isinstance(v, datetime.date) for v in vals):
                kind = "date"
            elif vals and all(isinstance(v, bool) for v in vals):
                kind = "bool"
            else:
                texts = [str(v) for v in vals]
                if any("\n" in t or len(t) > 80 for t in texts):
                    kind = "memo"
                elif len(vals) >= 12 and len(set(texts)) <= min(8, len(vals) // 4):
                    kind, choices = "choice", tuple(sorted(set(texts), key=str.lower))
            fields.append(Field(name=name, type=kind, choices=choices))
        self.fields = tuple(fields)
        self.records = {}
        for i, r in enumerate(rows, 1):
            row = []
            for f, v in zip(fields, list(r) + [None] * (len(fields) - len(r))):
                if v == "":
                    v = None
                if v is not None and f.type in ("text", "memo", "choice") and not isinstance(v, str):
                    v = Field(type="number").edit_text(v) if type(v) in (int, float) else Field().show(v)
                row.append(v)
            self.records[i] = tuple(row)
        self._last = len(rows)
        self.changed()

    def is_empty(self):
        return not self.records and len(self.fields) <= 1

    # ================================================================ values
    def changed(self):
        self._shown = None

    def index(self, name):
        for i, f in enumerate(self.fields):
            if f.name.lower() == name.lower():
                return i
        return None

    def value(self, n, i):
        """The value of a field, calculated if it is a formula."""
        if self.fields[i].type != "formula":
            return self.records[n][i]
        book = self._formulas()
        s = book.sheets[0]
        rec = self.records[n]
        if self._in_book.get(n) is not rec:
            for c, (f, v) in enumerate(zip(self.fields, rec)):
                if f.type == "formula":
                    v = "=" + self._to_cells(f.formula, n) if f.formula else None
                    s.cells[n, c] = Cell(v)
                elif v is None:
                    s.cells.pop((n, c), None)
                else:
                    if isinstance(v, datetime.date):
                        v = numfmt.to_serial(v)
                    s.cells[n, c] = Cell(v, text=isinstance(v, str))
            self._in_book[n] = rec
            book.changed()
        v = book.value(n, i, s)
        return None if v == "" else v

    def _formulas(self):
        key = tuple((f.name, f.type, f.formula) for f in self.fields)
        if self._book is None or self._book[0] != key:
            self._book = key, Workbook()
            self._in_book = {}
        return self._book[1]

    def _to_cells(self, formula, n):
        def ref(m):
            if m.group(1) is None:
                return m.group(0)
            i = self.index(m.group(1))
            return "#REF!" if i is None else "%s%d" % (col_name(i), n + 1)
        return re.sub(r'"(?:[^"]|"")*"|\[([^\]]*)\]', ref, formula)

    def read_formula(self, text):
        """What was typed, [Price]*[Count], in its stored form. Raises FormulaError."""
        names = []

        def hide(m):
            if m.group(1) is None:
                return m.group(0)
            i = self.index(m.group(1).strip())
            if i is None:
                raise FormulaError(_("There is no field \"%s\"") % m.group(1))
            names.append(self.fields[i].name)
            return "_f%d_" % (len(names) - 1)
        t = re.sub(r'"(?:[^"]|"")*"|\[([^\]]*)\]', hide, text.strip().lstrip("="))
        out = delocalize("=" + t, FROM_LOCAL, numfmt.decimal_mark() == ",")
        parse(out)
        return re.sub(r"_f(\d+)_", lambda m: "[%s]" % names[int(m.group(1))], out[1:])

    def show_formula(self, f):
        names = []

        def hide(m):
            if m.group(1) is None:
                return m.group(0)
            names.append(m.group(1))
            return "_f%d_" % (len(names) - 1)
        t = re.sub(r'"(?:[^"]|"")*"|\[([^\]]*)\]', hide, f.formula)
        t = localize("=" + t, Workbook()._names(), numfmt.decimal_mark() == ",")[1:]
        return re.sub(r"_f(\d+)_", lambda m: "[%s]" % names[int(m.group(1))], t)

    def text(self, n, i):
        return self.fields[i].show(self.value(n, i))

    # ================================================================ choosing and sorting
    def shown(self):
        """Numbers of the records that pass the filter, in the chosen order."""
        if self._shown is None:
            rows = list(self.records)
            if self.filter:
                tests = [t for t in (self._test(*f) for f in self.filter) if t]
                fn = any if self.any else all
                rows = [n for n in rows if fn(t(n) for t in tests)] if tests else rows
            for name, down in reversed(self.sorting):
                i = self.index(name)
                if i is not None:
                    keys = {n: self._key(self.value(n, i)) for n in rows}
                    full = [n for n in rows if keys[n] is not None]
                    full.sort(key=keys.get, reverse=down)
                    rows = full + [n for n in rows if keys[n] is None]      # empty ones always last
            self._shown = rows
        return self._shown

    @staticmethod
    def _key(v):
        if v is None or v == "":
            return None
        if isinstance(v, bool):
            return 0, float(v), ""
        if isinstance(v, datetime.date):
            return 0, float(v.toordinal()), ""
        if isinstance(v, (int, float)):
            return 0, float(v), ""
        if isinstance(v, XlError):
            return 2, 0.0, v.code
        parts = re.split(r"(\d+)", str(v).lower().replace("ё", "е"))        # "House 9" before "House 10"
        return 1, 0.0, tuple((1, int(p), "") if p.isdecimal() else (0, 0, p) for p in parts if p) or ((0, 0, ""),)

    def _test(self, name, op, text):
        i = self.index(name)
        if i is None:
            return None
        f = self.fields[i]
        if op == "empty":
            return lambda n: self.value(n, i) in (None, "", False)
        if op == "full":
            return lambda n: self.value(n, i) not in (None, "", False)
        if op == "has":
            low = text.lower()
            return lambda n: low in self.text(n, i).lower()
        want = text
        if f.type == "date":
            want = parse_date(text)
        elif f.type == "bool":
            want = yes(text)
        elif f.numeric:
            want = numfmt.parse_input(text)[0]
        want = self._key(want)

        def test(n):
            v = self.value(n, i)
            if f.type == "bool":
                v = bool(v)
            v = self._key(v)
            if v is None or want is None:
                return (v is want) if op == "=" else (v is not want) if op == "<>" else False
            return {"=": v == want, "<>": v != want, "<": v < want, "<=": v <= want, ">": v > want, ">=": v >= want}[op]
        return test

    # ================================================================ changes, inside of "with doc.edit():"
    def add(self, values=None):
        self._last += 1
        n = max(self._last, max(self.records, default=0) + 1)
        self._last = n
        self.put(self.records, n, tuple(values) if values is not None else self.blank())
        return n

    def blank(self):
        out = []
        for f in self.fields:
            v = None
            if f.default:
                t = f.default
                if f.type == "date" and t.strip().lower() in ("=", "today", _("today")):
                    v = datetime.date.today()
                else:
                    try:
                        v = f.read(t)
                    except ValueError:
                        pass
            out.append(v)
        return tuple(out)

    def set(self, n, i, v):
        r = self.records[n]
        if r[i] != v or type(r[i]) is not type(v):
            self.put(self.records, n, r[:i] + (v,) + r[i + 1:])

    def delete(self, numbers):
        for n in numbers:
            self.put(self.records, n, GONE)

    def set_field(self, i, new):
        """Another name or type. Values that do not fit the new type are lost: see misfits()."""
        old = self.fields[i]
        self.assign(self, "fields", self.fields[:i] + (new,) + self.fields[i + 1:])
        if new.type != old.type:
            for n, r in list(self.records.items()):
                self.put(self.records, n, r[:i] + (convert(old, new, r[i]),) + r[i + 1:])
        if new.name != old.name:
            sub = "[%s]" % old.name
            self.assign(self, "fields", tuple(f.copy(formula=f.formula.replace(sub, "[%s]" % new.name)) if sub in f.formula else f
                                              for f in self.fields))

            def tests(v):
                return tuple(((new.name if t[0] == old.name else t[0]),) + tuple(t[1:]) for t in v)
            self.assign(self, "filter", tests(self.filter))
            self.assign(self, "sorting", tests(self.sorting))
            for k, (a, b, c) in list(self.queries.items()):
                self.put(self.queries, k, (tests(a), b, tests(c)))

    def misfits(self, i, new):
        old = self.fields[i]
        return sum(1 for r in self.records.values() if r[i] not in (None, "") and convert(old, new, r[i]) is None)

    def add_field(self, at, field):
        self.assign(self, "fields", self.fields[:at] + (field,) + self.fields[at:])
        for n, r in list(self.records.items()):
            self.put(self.records, n, r[:at] + (None,) + r[at:])

    def delete_field(self, i):
        name = self.fields[i].name
        self.assign(self, "fields", self.fields[:i] + self.fields[i + 1:])
        for n, r in list(self.records.items()):
            self.put(self.records, n, r[:i] + r[i + 1:])
        self.assign(self, "filter", tuple(t for t in self.filter if t[0] != name))
        self.assign(self, "sorting", tuple(t for t in self.sorting if t[0] != name))

    def move_field(self, i, j):
        def move(t):
            t = list(t)
            t.insert(j, t.pop(i))
            return tuple(t)
        self.assign(self, "fields", move(self.fields))
        for n, r in list(self.records.items()):
            self.put(self.records, n, move(r))

    # ================================================================ tables and reports
    def table(self, all_fields=True):
        """Rows of texts with the headings."""
        cols = [i for i, f in enumerate(self.fields) if all_fields or not f.hidden]
        return [[self.fields[i].name for i in cols]] + [[self.text(n, i) for i in cols] for n in self.shown()]

    def workbook(self):
        """The records as a workbook, numbers and dates as such."""
        from .dates import date_code
        from .sheet import PLAIN
        book = Workbook()
        s = book.sheets[0]
        for c, f in enumerate(self.fields):
            s.cells[0, c] = Cell(f.name, PLAIN._replace(bold=True), True)
            s.widths[c] = min(40, max(10, len(f.name) + 2, *(len(self.text(n, c)) + 1 for n in self.shown()[:200]), 10))
            code = date_code() if f.type == "date" else f.code
            for r, n in enumerate(self.shown(), 1):
                v = self.value(n, c)
                if v is None:
                    continue
                if isinstance(v, datetime.date):
                    v = numfmt.to_serial(v)
                s.cells[r, c] = Cell(v, PLAIN._replace(fmt=code), isinstance(v, str))
        s.freeze = (1, 0)
        book.changed()
        return book

    def report(self, about):
        """about: {"title", "fields": [names], "group": name or "", "totals": {name: "sum"...}, "details": bool}
        Returns [(kind, [texts])]: kind is "title", "head", "row", "group", "total" or "gap"."""
        cols = [i for i in (self.index(n) for n in about["fields"]) if i is not None]
        g = self.index(about["group"]) if about.get("group") else None
        totals = about.get("totals", {})
        rows = self.shown()
        out = [("title", [about["title"]]), ("head", [self.fields[i].name for i in cols])]

        def total(some, label):
            cells = []
            for i in cols:
                f = self.fields[i]
                how = totals.get(f.name)
                cells.append(_calc(how, [self.value(n, i) for n in some], f) if how else "")
            first = next((k for k, c in enumerate(cells) if not c), None)
            if first is None:
                out.append(("group", [label]))
            else:
                cells[first] = label
            out.append(("total", cells))

        if g is None:
            out += [("row", [self.text(n, i) for i in cols]) for n in rows]
        else:
            groups = {}
            for n in rows:
                groups.setdefault(self.text(n, g), []).append(n)
            keys = sorted(groups, key=lambda t: (self._key(self.value(groups[t][0], g)) is None,
                                                 self._key(self.value(groups[t][0], g)) or ()))
            for t in keys:
                name = "%s: %s" % (self.fields[g].name, t or _("(empty)"))
                if about.get("details", True):
                    out.append(("group", [name]))
                    out += [("row", [self.text(n, i) for i in cols]) for n in groups[t]]
                    if totals:
                        total(groups[t], _("Total: %d") % len(groups[t]))
                    out.append(("gap", []))
                else:
                    total(groups[t], "%s (%d)" % (t or _("(empty)"), len(groups[t])))
        total(rows, _("In all: %d") % len(rows))
        return out


def _calc(how, values, f):
    nums = [v for v in values if type(v) in (int, float)]
    if how == "count":
        return str(sum(v not in (None, "", False) for v in values))
    if not nums:
        dates = [v for v in values if isinstance(v, datetime.date)]
        return f.show(min(dates) if how == "min" else max(dates)) if dates and how in ("min", "max") else ""
    v = {"sum": sum, "min": min, "max": max, "avg": lambda x: sum(x) / len(x)}[how](nums)
    if isinstance(v, float):
        v = float("%.12g" % v)
    if how == "avg" and f.digits is None and f.type != "money":
        v = round(v, 2)
    return f.show(v)


def total_names():
    return [("", _("no")), ("sum", _("sum")), ("avg", _("average")), ("count", _("how many")), ("min", _("smallest")),
            ("max", _("largest"))]


def convert(old, new, v):
    if v is None or new.type == "formula" or old.type == "formula":
        return None
    if new.type in ("text", "memo", "choice"):
        return old.edit_text(v) or None
    if new.type == "bool":
        return v if isinstance(v, bool) else yes(old.edit_text(v))
    if new.type in ("number", "money") and type(v) in (int, float):
        return v
    try:
        return new.read(old.edit_text(v))
    except ValueError:
        return None


def clean_name(text):
    """A name for a field: it stands in square brackets in formulas."""
    return re.sub(r"[\[\]{}\n\r\t]+", " ", text).strip()[:60]


def _stored(f, v):
    if v is None or f.type == "formula":
        return None
    if f.type == "date":
        try:
            return datetime.datetime.strptime(v, "%Y-%m-%d").date()
        except (ValueError, TypeError):
            return None
    if f.type in ("number", "money"):
        return v if type(v) in (int, float) else None
    if f.type == "bool":
        return bool(v)
    return str(v)


# ================================================================ dBase
_DBF_CODECS = {0x26: "cp866", 0x65: "cp866", 0xC9: "cp1251", 0x03: "cp1252", 0x57: "cp1252", 0x01: "cp437", 0x02: "cp850"}


def read_dbf(data):
    """(names, rows, types) of a dBase III/IV or FoxPro table."""
    if len(data) < 33:
        raise FormatError(_("The file is damaged or is not a dBase table"))
    count, head, size = struct.unpack("<IHH", data[4:12])
    codec = _DBF_CODECS.get(data[29])
    fields, i = [], 32
    while i + 32 <= min(head, len(data)) and data[i] != 0x0D:
        raw = data[i:i + 32]
        fields.append((raw[:11].split(b"\0")[0], chr(raw[11]), raw[16], raw[17]))
        i += 32
    if not fields or size < 1 + sum(f[2] for f in fields) or head > len(data):
        raise FormatError(_("The file is damaged or is not a dBase table"))
    if codec is None:
        from ded import encodings
        body = data[head:head + size * min(count, 2000)]
        codec = "cp866" if sum(0x80 <= b <= 0xAF for b in body) > sum(0xC0 <= b for b in body) else "cp1251"
        if all(b < 128 for b in body):
            codec = encodings.normalize("cp1252")
    kinds = {"N": "number", "F": "number", "I": "number", "Y": "money", "B": "number", "D": "date", "L": "bool", "M": "memo"}
    rows = []
    for r in range(count):
        at = head + r * size
        rec = data[at:at + size]
        if len(rec) < size:
            break
        if rec[:1] == b"*":         # deleted
            continue
        row, p = [], 1
        for _name, kind, n, dec in fields:
            raw = rec[p:p + n]
            p += n
            t = raw.decode(codec, "replace").rstrip(" \0")
            v = None
            try:
                if kind in "NF":
                    v = (float(t) if "." in t or dec else int(t)) if t.strip(" *") else None
                elif kind == "I":
                    v = struct.unpack("<i", raw)[0]
                elif kind == "Y":
                    v = struct.unpack("<q", raw)[0] / 10000
                elif kind == "B" and n == 8:
                    v = struct.unpack("<d", raw)[0]
                elif kind == "D":
                    v = datetime.date(int(t[:4]), int(t[4:6]), int(t[6:8])) if t.strip() else None
                elif kind == "L":
                    v = t.upper() in ("T", "Y") if t.strip(" ?") else None
                elif kind == "M":
                    v = None            # the texts are in another file
                else:
                    v = t or None
            except (ValueError, struct.error):
                v = None
            row.append(v)
        rows.append(row)
    return [n.decode(codec, "replace") for n, _k, _s, _d in fields], rows, [kinds.get(k, "text") for _n, k, _s, _d in fields]
