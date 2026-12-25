"""Reading and writing workbooks: XLSX, ODS, CSV, TSV, HTML."""

import copy
import csv
import datetime
import html
import io
import re
import zipfile
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape, quoteattr

from ded import encodings
from ded.i18n import _

from . import numfmt
from .base import FormatError
from .formula import (ERRORS, MAX_COLS, MAX_ROWS, VALUE, FormulaError, XlError, cell_name, col_name, parse, parse_range,
                      quote_sheet, range_name, tokens)
from .functions import NEW_IN_2010
from .sheet import CHART_KINDS, COLORS, DEFAULT_WIDTH, PLAIN, Cell, Chart, Series, Sheet, Style

_BAD_XML = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
MAX_UNZIPPED = 1 << 30


def load(book, data, ext):
    if not data:
        return None                     # an empty file is an empty workbook
    from .formats import load_workbook
    return load_workbook(data, ext, book)


def dump(book, ext):
    if ext in (".xlsx", ".xlsm"):
        return dump_xlsx(book)
    if ext == ".ods":
        return dump_ods(book)
    if ext in (".csv", ".tsv"):
        return dump_csv(book, ext)
    if ext in (".html", ".htm"):
        return dump_html(book)
    raise FormatError(ext)


# ---------------------------------------------------------------- colors
# the colors of the program as they look in Excel
FONT_RGB = {"red": "C00000", "green": "00803C", "blue": "1F4FBF", "yellow": "B8860B", "cyan": "007F8F",
            "magenta": "8B2FA0", "gray": "808080", "white": "FFFFFF"}
FILL_RGB = {"red": "F8CBCB", "green": "CDEBCF", "blue": "CFE0F8", "yellow": "FFF2B3", "cyan": "C9EEF0",
            "magenta": "EBD3F3", "gray": "E0E0E0", "white": "FFFFFF"}


def _hue(rgb, fill):
    """The nearest of the program's colors, None for the usual black on white."""
    try:
        r, g, b = (int(rgb[-6:][i:i + 2], 16) for i in (0, 2, 4))
    except (ValueError, TypeError):
        return None
    hi, lo = max(r, g, b), min(r, g, b)
    if hi - lo < 24:
        if fill:
            return None if lo > 245 or hi < 10 else "gray"
        return None if hi < 90 else "white" if lo > 230 else "gray"
    import colorsys
    h = colorsys.rgb_to_hsv(r / 255, g / 255, b / 255)[0] * 360
    for limit, name in ((22, "red"), (68, "yellow"), (165, "green"), (198, "cyan"), (262, "blue"), (335, "magenta")):
        if h < limit:
            return name
    return "red"


# ---------------------------------------------------------------- XLSX
# parts of a file that would be lost
_LOST = [("xl/vbaProject.bin", "macros"), ("xl/pivotTables/", "pivot"), ("xl/media/", "pictures"),
         ("xl/slicers/", "slicers"), ("xl/externalLinks/", "links"), ("xl/activeX/", "forms"),
         ("xl/ctrlProps/", "forms")]


def _lost_name(key):
    return {"macros": _("macros"), "pivot": _("pivot tables"), "pictures": _("pictures"), "slicers": _("slicers"),
            "links": _("links to other files"), "forms": _("buttons and forms"),
            "conditional": _("conditional formatting"), "charts": _("some charts"),
            "comments": _("comments"), "arrays": _("formulas for several cells at once"), "formulas": _("some formulas"),
            "tables": _("table styles"), "validation": _("lists of allowed values")}[key]


_XF = ("numFmtId", "fontId", "fillId", "borderId", "xfId", "quotePrefix", "pivotButton", "applyNumberFormat", "applyFont", "applyFill",
       "applyBorder", "applyAlignment", "applyProtection")
_STRINGS = b'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>'
_MERGE = re.compile(rb'<(?:\w+:)?mergeCell\s[^>]*?ref="([A-Z]+\d+:[A-Z]+\d+)"')


def _light(data, z):
    """(the file without thousands of joined cells, over which openpyxl would think for hours; {sheet: these places})"""
    found = {}
    for name in z.namelist():
        if name.startswith("xl/worksheets/") and name.endswith(".xml"):
            raw = z.read(name)
            if raw.count(b"mergeCell ") > 1000:
                found[name] = [parse_range(m.decode()) for m in _MERGE.findall(raw)]
    if not found:
        return data, found
    parts = {n: z.read(n) for n in z.namelist()}
    for name in found:
        parts[name] = re.sub(rb"<((?:\w+:)?mergeCells)[ >].*?</\1>", b"", parts[name], flags=re.S)
    from .deck import _R, _read_rels
    from .markup import read_xml
    rels = _read_rels(z, "xl/workbook.xml")
    top = read_xml(z, "xl/workbook.xml")
    names = {rels.get(el.get("{%s}id" % _R), (None, None))[1]: el.get("name") for el in top.iter() if el.tag.endswith("}sheet")}
    return _zipped(parts), {names.get(part): places for part, places in found.items()}


def _zipped(parts):
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as new:
        for name, body in parts.items():
            new.writestr(name, body)
    return out.getvalue()


def _repaired(data):
    """A workbook without the things over which openpyxl stumbles."""
    z = zipfile.ZipFile(io.BytesIO(data))
    parts = {n: z.read(n) for n in z.namelist()}
    if "xl/sharedStrings.xml" not in parts:
        parts["xl/sharedStrings.xml"] = _STRINGS
    raw = parts.get("xl/styles.xml")
    if raw:
        raw = re.sub(rb"<mc:AlternateContent.*?</mc:AlternateContent>", lambda m: b"".join(
            re.findall(rb"<mc:Fallback[^>]*>(.*?)</mc:Fallback>", m.group(0), re.S)), raw, flags=re.S)
        raw = re.sub(rb"<((?:\w+:)?(?:cellStyles|extLst|tableStyles))[ >].*?</\1>|<(?:\w+:)?cellStyles[^>]*/>", b"", raw, flags=re.S)

        def only_known(m):
            kept = [a for a in re.findall(rb'([\w:]+)(\s*=\s*"[^"]*")', m.group(2)) if a[0].decode() in _XF]
            return b"<" + m.group(1) + b" " + b" ".join(k + v for k, v in kept) + m.group(3)
        parts["xl/styles.xml"] = re.sub(rb"<((?:\w+:)?xf)\s([^>]*?)(/?>)", only_known, raw)
    return _zipped(parts)


def _open_xlsx(data):
    import warnings

    import openpyxl
    error = None
    for mend in (False, True):
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                return openpyxl.load_workbook(io.BytesIO(_repaired(data) if mend else data))
        except Exception as e:
            error = error or e
    raise FormatError(_("The file is damaged or is not a workbook") + "\n%s" % (str(error)[:200] or type(error).__name__))


def load_xlsx(book, data, names, z):
    data, joined = _light(data, z)
    wb = _open_xlsx(data)
    lost = [key for part, key in _LOST if any(n.startswith(part) for n in names)]
    sheets = []
    styles = {}
    answers = _Answers(data)
    tables = _tables_of(wb)
    for ws in wb.worksheets:
        s = Sheet(ws.title)
        sheets.append(s)
        formulas = {}
        s.known = _Known(answers, ws.title, formulas)
        for (r, c), x in ws._cells.items():
            if x.value is None and not x.has_style:
                continue
            style = PLAIN
            if x.has_style:
                key = tuple(x._style)
                style = styles.get(key)
                if style is None:
                    style = styles[key] = _style_in(x)
            v, is_text = _value_in(x)
            if tables and type(v) is str and v[:1] == "=" and not is_text:
                v = _plain_tables(v, tables, ws.title, r - 1)
            if v is not None or style != PLAIN:
                s.cells[r - 1, c - 1] = Cell(v, style, is_text)
                if x.data_type == "f":
                    formulas[r - 1, c - 1] = v
            if tables and x.data_type == "f" and (r - 1, c - 1) in formulas:
                formulas[r - 1, c - 1] = s.cells[r - 1, c - 1].v
            if x.comment:
                s.notes[r - 1, c - 1] = x.comment.text
        for name, dim in ws.column_dimensions.items():
            from openpyxl.utils import column_index_from_string
            first = dim.min or column_index_from_string(name)
            for c in range(first - 1, min(dim.max or first, first + 500)):
                if dim.width and dim.customWidth:
                    s.widths[c] = max(1, min(int(round(dim.width)), 200))
                if dim.hidden:
                    s.hidden_cols |= {c}
        s.hidden_rows = frozenset(r - 1 for r, dim in ws.row_dimensions.items() if dim.hidden)
        s.merges = tuple((m.min_row - 1, m.min_col - 1, m.max_row - 1, m.max_col - 1) for m in ws.merged_cells.ranges)
        s.merges += tuple(m for m in joined.get(ws.title, ()) if m)
        if ws.freeze_panes:
            area = parse_range(ws.freeze_panes)
            s.freeze = area[:2] if area else (0, 0)
        if ws.auto_filter.ref:
            _filter_in(s, ws)
        s.keep = {"page_setup": ws.page_setup, "page_margins": ws.page_margins, "print_options": ws.print_options,
                  "tab": ws.sheet_properties.tabColor, "state": ws.sheet_state,
                  "heights": {r: d.height for r, d in ws.row_dimensions.items() if d.height}}
        for ch in ws._charts:
            chart = _chart_in(ch)
            if chart is None:
                lost.append("charts")
            else:
                s.charts += (chart,)
        if len(ws.conditional_formatting):
            lost.append("conditional")
        if ws.data_validations and ws.data_validations.dataValidation:
            lost.append("validation")
        if ws.tables:
            lost.append("tables")
    if not sheets:
        raise FormatError(_("There are no sheets with cells in this file"))
    book.sheets = tuple(sheets)
    active = wb.active
    book.active = next((i for i, ws in enumerate(wb.worksheets) if ws is active), 0)
    book.names, book.labels = {}, {}
    for name, d in wb.defined_names.items():
        if d.attr_text and not d.hidden and not name.startswith("_xlnm"):
            book.names[name.lower()] = _plain_tables("=" + d.attr_text, tables, None, 0) if tables else "=" + d.attr_text
            book.labels[name.lower()] = name
    lost = list(dict.fromkeys(lost))
    book.lossy = ", ".join(_lost_name(k) for k in lost) if lost else False


class _Answers:
    """What the file says the formulas are equal to. Read only when we cannot calculate one of them."""

    def __init__(self, data):
        self.data = data
        self.sheets = None

    def of(self, name, r, c):
        if self.sheets is None:
            import warnings

            import openpyxl
            try:
                with warnings.catch_warnings():
                    warnings.simplefilter("ignore")
                    wb = openpyxl.load_workbook(io.BytesIO(self.data), data_only=True)
                self.sheets = {ws.title: ws._cells for ws in wb.worksheets}
            except Exception:           # the values are only a help
                self.sheets = {}
            self.data = None
        x = self.sheets.get(name, {}).get((r + 1, c + 1))
        return None if x is None else _value_in(x)[0]


class _Known:
    """The part of a sheet: Sheet.known for files of openpyxl."""

    def __init__(self, answers, name, formulas):
        self.answers, self.name, self.formulas = answers, name, formulas

    def get(self, key, other=None):
        f = self.formulas.get(key)
        if f is None:
            return other
        v = self.answers.of(self.name, *key)
        return other if v is None else (f, v)


def _tables_of(wb):
    """{name: (sheet, r1, c1, r2, c2, lines of the heading, lines of totals, [columns])}"""
    out = {}
    for ws in wb.worksheets:
        for t in ws.tables.values():
            area = parse_range(t.ref or "")
            if area:
                head = 1 if t.headerRowCount is None else t.headerRowCount
                out[(t.displayName or t.name or "").lower()] = (ws.title,) + tuple(area) + (
                    head, t.totalsRowCount or 0, [re.sub(r"_x000[aAdD]_", " ", c.name or "").strip().lower() for c in t.tableColumns])
    return out


_IN_TABLE = re.compile(r"\"(?:[^\"]|\"\")*\"|'(?:[^']|'')*'!|(?<![\w.!\]\\])((?:[^\W\d]|\\)[\w.\\]*)(\[(?:[^\[\]']|'.|\[(?:[^\[\]']|'.)*\])*\])?(?![\w.(!])")


def _plain_tables(formula, tables, sheet, row):
    """Places in "smart tables" (Sales[[#This Row],[Price]]) as ordinary ones."""
    def change(m):
        t = tables.get((m.group(1) or "").lower())
        if t is None:
            return m.group(0)
        name, r1, c1, r2, c2, head, total, columns = t
        rows, cols = set(), []
        inside = (m.group(2) or "[]")[1:-1]
        parts = re.findall(r"\[((?:[^\[\]']|'.)*)\]", inside) if re.match(r"@?\[|#[^\[]*,", inside) else [inside] if inside else []
        if inside.startswith("@"):
            rows.add("#this row")
            parts = parts or [inside[1:]] if inside[1:] else []
        for p in parts:
            p = re.sub(r"'(.)", r"\1", p).strip().lower() if p.strip()[:1] != "#" else p.strip().lower()
            if p[:1] == "#":
                rows.add(p)
            elif re.sub(r"\s", " ", p) in columns:
                cols.append(columns.index(re.sub(r"\s", " ", p)))
            else:
                return "#REF!"
        if cols:
            c1, c2 = c1 + min(cols), c1 + max(cols)
        top, end = r1 + head, r2 - total
        if "#this row" in rows:
            top = end = row
        elif "#all" in rows:
            top, end = r1, r2
        elif "#headers" in rows:
            top, end = r1, end if "#data" in rows else r1
        elif "#totals" in rows:
            if not total:
                return "#REF!"
            top, end = top if "#data" in rows else r2, r2
        text = "$%s$%d" % (col_name(c1), top + 1)
        if (top, c1) != (end, c2):
            text += ":$%s$%d" % (col_name(c2), end + 1)
        if "#this row" in rows:
            text = text.replace("$%d" % (row + 1), str(row + 1))
        return text if name == sheet else quote_sheet(name) + "!" + text
    return _IN_TABLE.sub(change, formula)


def _value_in(x):
    """(value, is it a text that begins with "=")"""
    v = x.value
    if v is None or isinstance(v, bool):
        return v, False
    if isinstance(v, (int, float)):
        return (int(v) if isinstance(v, float) and v.is_integer() and abs(v) < 1e15 else v), False
    if isinstance(v, (datetime.date, datetime.time, datetime.timedelta)):
        n = numfmt.to_serial(v)
        return (int(n) if n == int(n) else n), False
    if hasattr(v, "text") and hasattr(v, "ref"):            # an array formula
        t = v.text or ""
        return (t if t.startswith("=") else "=" + t), False
    v = str(v)
    if x.data_type == "f":
        return _formula_in(v), False
    if x.data_type == "e":
        return ERRORS.get(v, VALUE), False
    return v, v.startswith("=")


def _formula_in(f):
    return re.sub(r"_xl(?:fn|ws)\.(?:_xlws\.)?", "", f) if "_xl" in f else f


def _formula_out(f):
    """Newer functions have a prefix in files, otherwise Excel shows #NAME?"""
    try:
        toks = tokens(f[1:])
    except FormulaError:
        return f
    return "=" + "".join("_xlfn." + s if k == "func" and s.upper() in NEW_IN_2010 else s for k, s, _p in toks)


def _style_in(x):
    f, a = x.font, x.alignment
    fmt = x.number_format
    color = f.color.rgb if f.color is not None and f.color.type == "rgb" else None
    fill = None
    if x.fill is not None and getattr(x.fill, "fill_type", None) == "solid":
        fg = x.fill.fgColor
        fill = _hue(fg.rgb, True) if fg.type == "rgb" else _theme_hue(fg)
    if f.color is not None and f.color.type == "theme":
        color = _theme_hue(f.color, text=True)
    else:
        color = _hue(color, False) if color else None
    b = x.border
    border = any(getattr(b, side) is not None and getattr(b, side).style for side in ("left", "right", "top", "bottom"))
    style = Style(None if fmt == "General" else fmt, bool(f.b), bool(f.i), bool(f.u),
                  {"left": "l", "center": "c", "right": "r", "centerContinuous": "c"}.get(a.horizontal),
                  color, fill, bool(a.wrap_text), border, None)
    extra = (copy.copy(f), copy.copy(x.fill), copy.copy(b), copy.copy(a), copy.copy(x.protection), style)
    return style._replace(extra=_Extra(extra))


def _theme_hue(color, text=False):
    if color.type != "theme":
        return None
    n = color.theme
    if text:
        return {0: "white", 2: "white"}.get(n) or {4: "blue", 5: "yellow", 6: "gray", 7: "yellow", 8: "blue",
                                                  9: "green"}.get(n)
    if n in (0, 2):
        return "gray" if (color.tint or 0) < -0.02 else None
    return {1: "gray", 3: "blue", 4: "blue", 5: "yellow", 6: "gray", 7: "yellow", 8: "blue", 9: "green"}.get(n)


class _Extra:
    """Fonts, borders and colors of a loaded cell exactly as they were. Compared as one thing."""

    __slots__ = ("parts",)

    def __init__(self, parts):
        self.parts = parts


def _style_out(cell, s, cache):
    """Set the style of an openpyxl cell."""
    done = cache.get(s)
    if done is None:
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        old = s.extra.parts if s.extra else None
        was = old[5] if old else PLAIN
        font = copy.copy(old[0]) if old else Font(name="Calibri", size=11)
        font = Font(name=font.name, size=font.size, bold=s.bold, italic=s.italic,
                    underline=(font.u or "single") if s.underline else None, strike=font.strike,
                    vertAlign=font.vertAlign, charset=font.charset, scheme=font.scheme, family=font.family,
                    color=font.color if old and s.color == was.color else FONT_RGB[s.color] if s.color else None)
        fill = old[1] if old and s.fill == was.fill else PatternFill("solid", fgColor=FILL_RGB[s.fill]) if s.fill \
            else PatternFill()
        if old and s.border == was.border:
            border = old[2]
        else:
            side = Side(style="thin", color="A0A0A0") if s.border else None
            border = Border(left=side, right=side, top=side, bottom=side) if side else Border()
        a = old[3] if old else Alignment()
        align = Alignment(horizontal=a.horizontal if old and s.align == was.align else
                          {"l": "left", "c": "center", "r": "right"}.get(s.align),
                          vertical=a.vertical, wrap_text=s.wrap or None, indent=a.indent or 0,
                          text_rotation=a.text_rotation or 0, shrink_to_fit=a.shrink_to_fit)
        done = cache[s] = (font, fill, border, align, old[4] if old else None, s.fmt or "General")
    font, fill, border, align, protection, fmt = done
    cell.font, cell.fill, cell.border, cell.alignment, cell.number_format = font, fill, border, align, fmt
    if protection is not None:
        cell.protection = protection


def dump_xlsx(book):
    import openpyxl
    from openpyxl.comments import Comment
    from openpyxl.utils import get_column_letter
    from openpyxl.workbook.defined_name import DefinedName
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    cache = {}
    ids = {}
    values = {}                 # calculated values, for programs that do not calculate
    for n, s in enumerate(book.sheets):
        ws = wb.create_sheet(s.name)
        shown = values[n + 1] = {}
        for (r, c) in sorted(s.cells):
            cell = s.cells[r, c]
            x = ws.cell(r + 1, c + 1)
            v = cell.v
            if cell.is_formula:
                x.value = _formula_out(v)
                shown[cell_name(r, c)] = book.value(r, c, s)
            elif isinstance(v, XlError):
                x.value = v.code
                x.data_type = "e"
            elif isinstance(v, str):
                x.value = _BAD_XML.sub("", v)[:32767]
                x.data_type = "s"
            elif v is not None:
                x.value = v
            if cell.style != PLAIN:
                key = id(cell.style.extra), cell.style._replace(extra=None)
                sid = ids.get(key)
                if sid is None:
                    _style_out(x, cell.style, cache)
                    ids[key] = x._style
                else:
                    x._style = copy.copy(sid)
        for (r, c), text in s.notes.items():
            ws.cell(r + 1, c + 1).comment = Comment(_BAD_XML.sub("", text), "Dornix Office")
        for c, w in s.widths.items():
            ws.column_dimensions[get_column_letter(c + 1)].width = w
        for c in range(s.size()[1]):            # the program's usual width is not Excel's
            if c not in s.widths:
                ws.column_dimensions[get_column_letter(c + 1)].width = DEFAULT_WIDTH + 0.7109375
        for c in s.hidden_cols:
            ws.column_dimensions[get_column_letter(c + 1)].hidden = True
        for r in s.hidden_rows:
            ws.row_dimensions[r + 1].hidden = True
        for m in s.merges:
            ws.merged_cells.add(range_name(*m))
        if s.freeze != (0, 0):
            ws.freeze_panes = cell_name(*s.freeze)
        if s.filter:
            _filter_out(ws, s, book)
        for name in ("page_setup", "page_margins", "print_options"):
            if s.keep.get(name) is not None:
                setattr(ws, name, copy.copy(s.keep[name]))
                getattr(ws, name)._parent = ws
        if s.keep.get("tab") is not None:
            ws.sheet_properties.tabColor = s.keep["tab"]
        if s.keep.get("state") in ("hidden", "veryHidden"):
            ws.sheet_state = s.keep["state"]
        for r, h in s.keep.get("heights", {}).items():
            ws.row_dimensions[r].height = h
        row = 1
        for ch in s.charts:
            row = _chart_out(ws, ch, row, s)
    wb.active = book.active
    if wb.active.sheet_state != "visible":
        wb.active.sheet_state = "visible"
    for key, target in book.names.items():
        wb.defined_names[book.labels[key]] = DefinedName(book.labels[key], attr_text=target[1:])
    wb.calculation.fullCalcOnLoad = True
    out = io.BytesIO()
    wb.save(out)
    return _with_values(out.getvalue(), values)


_CELL_F = re.compile(rb'<c r="([A-Z]+\d+)"((?: s="\d+")?)(?: t="\w+")?><f>(.*?)</f><v ?/?>(?:</v>)?</c>', re.S)


def _with_values(data, values):
    """openpyxl writes formulas without their results. Then a phone or a preview shows empty
    cells, so the results are put in here."""
    if not any(values.values()):
        return data
    src = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for item in src.infolist():
            raw = src.read(item)
            m = re.match(r"xl/worksheets/sheet(\d+)\.xml$", item.filename)
            if m and values.get(int(m.group(1))):
                shown = values[int(m.group(1))]

                def put(m):
                    v = shown.get(m.group(1).decode())
                    if v is None:
                        return m.group(0)
                    if isinstance(v, bool):
                        kind, t = b' t="b"', b"1" if v else b"0"
                    elif isinstance(v, XlError):
                        code = v.code if v.code != "#CIRC!" else "#REF!"
                        kind, t = b' t="e"', code.encode()
                    elif isinstance(v, str):
                        kind, t = b' t="str"', escape(_BAD_XML.sub("", v)).encode("utf-8")
                    else:
                        kind, t = b"", repr(v).encode()
                    return b'<c r="%s"%s%s><f>%s</f><v>%s</v></c>' % (m.group(1), m.group(2), kind, m.group(3), t)
                raw = _CELL_F.sub(put, raw)
            z.writestr(item.filename, raw)
    return out.getvalue()


# ---------------------------------------------------------------- the filter
def _filter_in(s, ws):
    area = parse_range(ws.auto_filter.ref)
    if area is None:
        return
    conds = []
    for fc in ws.auto_filter.filterColumn:
        c = area[1] + fc.colId
        if fc.customFilters is not None and len(fc.customFilters.customFilter) == 1:
            f = fc.customFilters.customFilter[0]
            op = {"equal": "", "notEqual": "<>", "lessThan": "<", "greaterThan": ">", "lessThanOrEqual": "<=",
                  "greaterThanOrEqual": ">="}.get(f.operator or "equal", "")
            conds.append((c, op + str(f.val)))
        elif fc.filters is not None and len(fc.filters.filter) == 1:
            conds.append((c, str(fc.filters.filter[0])))
    s.filter = area, tuple(conds)


def _filter_out(ws, s, book):
    from openpyxl.worksheet.filters import CustomFilter, CustomFilters, FilterColumn, Filters
    area, conds = s.filter
    ws.auto_filter.ref = range_name(*area)
    for c, cond in conds:
        m = re.match(r"(<=|>=|<>|<|>|=)?(.*)$", str(cond), re.S)
        op, val = m.groups()
        n = numfmt.parse_number(val)
        fc = FilterColumn(colId=c - area[1])
        if op in (None, "=") and not re.search(r"[*?]", val):
            fc.filters = Filters(filter=[val])
        else:
            fc.customFilters = CustomFilters(customFilter=[CustomFilter(operator={
                "<": "lessThan", ">": "greaterThan", "<=": "lessThanOrEqual", ">=": "greaterThanOrEqual",
                "<>": "notEqual"}.get(op, "equal"), val=val if n is None else repr(n))])
        ws.auto_filter.filterColumn.append(fc)


# ---------------------------------------------------------------- charts
def _chart_in(ch):
    kind = {"BarChart": "column", "LineChart": "line", "PieChart": "pie", "AreaChart": "area", "BarChart3D": "column",
            "LineChart3D": "line", "PieChart3D": "pie", "AreaChart3D": "area", "DoughnutChart": "pie"}.get(
        type(ch).__name__)
    if kind is None or len(getattr(ch, "_charts", [1])) > 1:
        return None
    if kind == "column" and getattr(ch, "barDir", "col") == "bar":
        kind = "bar"
    series = []
    for q in ch.series:
        ref = q.val.numRef.f if q.val is not None and q.val.numRef is not None else None
        if ref is None:
            return None
        name = ""
        if q.tx is not None:
            name = "=" + q.tx.strRef.f if q.tx.strRef is not None else q.tx.v or ""
        cats = ""
        if q.cat is not None:
            part = q.cat.strRef or q.cat.numRef
            cats = "=" + part.f if part is not None else ""
        series.append(Series(name, cats, "=" + ref))
    return Chart(kind, _title_text(ch.title), tuple(series)) if series else None


def _title_text(title):
    try:
        return "".join(r.t for p in title.tx.rich.p for r in p.r or [])
    except (AttributeError, TypeError):
        return ""


def _chart_out(ws, chart, row, s):
    from openpyxl import chart as oc
    from openpyxl.chart.series import SeriesLabel
    from openpyxl.chart.data_source import AxDataSource, NumDataSource, NumRef, StrRef
    from openpyxl.chart.series import Series as OSeries
    kind = chart.kind if chart.kind in CHART_KINDS else "column"
    made = {"column": oc.BarChart, "bar": oc.BarChart, "line": oc.LineChart, "area": oc.AreaChart,
            "pie": oc.PieChart}[kind]()
    if kind in ("column", "bar"):
        made.type = "col" if kind == "column" else "bar"
    if chart.title:
        made.title = chart.title
    for i, q in enumerate(chart.series):
        if not q.vals.startswith("="):
            continue
        x = OSeries(idx=i, order=i)
        x.val = NumDataSource(numRef=NumRef(f=q.vals[1:]))
        if q.cats.startswith("="):
            x.cat = AxDataSource(strRef=StrRef(f=q.cats[1:]))
        if q.name:
            x.tx = SeriesLabel(strRef=StrRef(f=q.name[1:])) if q.name.startswith("=") else SeriesLabel(v=q.name)
        made.series.append(x)
    if kind != "pie":                       # newer openpyxl hides the axes otherwise
        made.x_axis.delete = made.y_axis.delete = False
    ws.add_chart(made, "%s%d" % (col_name(s.size()[1] + 1), row))
    return row + 16


# ---------------------------------------------------------------- CSV
def load_csv(book, data, ext):
    text, codec = encodings.decode(data)
    text = text.lstrip("\ufeff")
    first = text[:20000]
    m = re.match(r"sep=(.)\r?\n", text)         # Excel's own mark
    if m:
        delim, text = m.group(1), text[m.end():]
    elif ext in (".tsv", ".tab"):
        delim = "\t"
    else:
        delim = _delimiter(first)
    book.csv = {"delimiter": delim, "encoding": codec, "eol": "\r\n" if "\r\n" in first else "\n"}
    limit = csv.field_size_limit()
    s = Sheet(book.path and book.name.rsplit(".", 1)[0][:31] or _("Sheet%d") % 1)
    if book.bad_name(s.name):
        s.name = _("Sheet%d") % 1
    try:
        csv.field_size_limit(1 << 30)
        for r, row in enumerate(csv.reader(io.StringIO(text, newline=""), delimiter=delim)):
            if r >= MAX_ROWS:
                raise FormatError(_("The file has more than %d lines") % MAX_ROWS)
            for c, t in enumerate(row[:MAX_COLS]):
                if t != "":
                    s.cells[r, c] = csv_cell(t)
    except csv.Error as e:
        raise FormatError(str(e))
    finally:
        csv.field_size_limit(limit)
    book.sheets = (s,)
    book.active = 0
    book.changed()
    for c in range(min(s.size()[1], 200)):
        width = max((len(str(s.cells[r, c].v)) for r in range(min(200, s.size()[0])) if (r, c) in s.cells), default=0)
        if width >= DEFAULT_WIDTH:
            s.widths[c] = min(width + 1, 40)


def csv_cell(t):
    """Numbers and dates become numbers, but 007 and +7 921 stay texts: they are codes and phones."""
    s = t.strip()
    if re.match(r"0\d|\+", s) and not re.match(r"0?\d[./]\d", s) or t.startswith(("=", "'")) or len(s) > 25:
        return Cell(t, PLAIN, t.startswith("="))
    if re.match(r"\d{16,}$", s):
        return Cell(t)
    v, fmt = numfmt.parse_input(t)
    if isinstance(v, str):
        return Cell(t)
    return Cell(v, PLAIN._replace(fmt=fmt) if fmt else PLAIN)


def _delimiter(text):
    """The separator that gives the same number of columns in most lines."""
    best, score = ",", 0
    for d in ";\t,|":
        try:
            counts = [len(r) for r in csv.reader(io.StringIO(text[:text.rfind("\n") + 1] or text, newline=""),
                                                 delimiter=d) if r][:100]
        except csv.Error:
            continue
        usual = max(set(counts), key=counts.count) if counts else 1
        if usual > 1:
            sc = counts.count(usual) / len(counts) * (1 + min(usual, 30) / 100)
            if sc > score:
                best, score = d, sc
    return best


def read_csv(data):
    """A table of texts: [[text]]."""
    text = encodings.decode(data)[0].lstrip("\ufeff")
    limit = csv.field_size_limit()
    try:
        csv.field_size_limit(1 << 30)
        return [r for r in csv.reader(io.StringIO(text, newline=""), delimiter=_delimiter(text[:100000]))]
    except csv.Error as e:
        raise FormatError(str(e))
    finally:
        csv.field_size_limit(limit)


def dump_csv(book, ext):
    s = book.sheet
    about = book.csv or {}
    delim = about.get("delimiter") or ("\t" if ext == ".tsv" else ";" if numfmt.decimal_mark() == "," else ",")
    if ext == ".tsv":
        delim = "\t"
    out = io.StringIO(newline="")
    w = csv.writer(out, delimiter=delim, lineterminator=about.get("eol", "\r\n"))
    h, width = s.size()
    for r in range(h):
        row = [csv_text(book, s, r, c, delim) for c in range(width)]
        w.writerow(row)
    codec = about.get("encoding", "utf-8-sig")
    try:
        return out.getvalue().encode(codec, encodings.errors_for(codec))
    except (UnicodeEncodeError, LookupError):
        return out.getvalue().encode("utf-8-sig", "replace")


def csv_text(book, s, r, c, delim):
    """The whole value, not rounded to what the screen shows; dates as they are shown."""
    cell = s.cells.get((r, c))
    if cell is None or cell.v is None:
        return ""
    v = book.value(r, c, s)
    if isinstance(v, XlError):
        return v.code
    if type(v) in (int, float) and not numfmt.is_date_code(cell.style.fmt):
        t = numfmt.precise(float("%.15g" % v) if isinstance(v, float) else v)
        return t.replace(",", ".") if delim == "," else t
    return numfmt.show(v, cell.style.fmt)[0]


# ---------------------------------------------------------------- HTML
def dump_html(book, sheets=None):
    from .charts import to_svg
    out = ["<!DOCTYPE html>\n<html><head><meta charset=\"utf-8\"><title>%s</title>\n<style>"
           "body{font-family:Calibri,Arial,sans-serif;margin:2em}table{border-collapse:collapse;margin:1em 0}"
           "td{border:1px solid #ccc;padding:2px 6px;white-space:pre-wrap}.n{text-align:right}"
           "@media print{body{margin:0}}</style></head><body>" % html.escape(book.name)]
    for s in sheets or book.sheets:
        out.append("<h2>%s</h2>" % html.escape(s.name))
        h, w = s.size()
        out.append("<table>")
        for r in range(h):
            if r in s.hidden_rows:
                continue
            out.append("<tr>")
            for c in range(w):
                if c in s.hidden_cols:
                    continue
                m = s.merged(r, c)
                if m and m[:2] != (r, c):
                    continue
                text, color, v = book.shown(s, r, c)
                st = s.style(r, c)
                css = [n for on, n in ((st.bold, "font-weight:bold"), (st.italic, "font-style:italic"),
                                       (st.underline, "text-decoration:underline")) if on]
                color = color or st.color
                if color:
                    css.append("color:#" + FONT_RGB.get(color, "000000"))
                if st.fill:
                    css.append("background:#" + FILL_RGB[st.fill])
                if st.align:
                    css.append("text-align:" + {"l": "left", "c": "center", "r": "right"}[st.align])
                attr = ' class="n"' if type(v) in (int, float) and not st.align else ""
                if css:
                    attr += ' style="%s"' % ";".join(css)
                if m:
                    attr += ' colspan="%d" rowspan="%d"' % (m[3] - m[1] + 1, m[2] - m[0] + 1)
                out.append("<td%s>%s</td>" % (attr, html.escape(text)))
            out.append("</tr>\n")
        out.append("</table>")
        for ch in s.charts:
            out.append(to_svg(ch, *book.chart_data(s, ch)))
    out.append("</body></html>\n")
    return "".join(out).encode("utf-8", "replace")


# ---------------------------------------------------------------- ODS
_O = "urn:oasis:names:tc:opendocument:xmlns:"
_NS = {"office": _O + "office:1.0", "table": _O + "table:1.0", "text": _O + "text:1.0", "style": _O + "style:1.0",
       "fo": _O + "xsl-fo-compatible:1.0", "number": _O + "datastyle:1.0",
       "of": _O + "of:1.2", "dc": "http://purl.org/dc/elements/1.1/"}


def _q(name):
    p, n = name.split(":")
    return "{%s}%s" % (_NS[p], n)


def load_ods(book, z):
    if "META-INF/manifest.xml" in z.namelist() and b"encryption-data" in z.read("META-INF/manifest.xml"):
        raise FormatError(_("The file is protected by a password of another program"))
    try:
        root = ET.fromstring(z.read("content.xml"))
    except ET.ParseError as e:
        raise FormatError(str(e))
    styles = {}
    for st in root.iter(_q("style:style")):
        styles[st.get(_q("style:name"))] = _ods_style_in(st), st
    body = root.find("%s/%s" % (_q("office:body"), _q("office:spreadsheet")))
    if body is None:
        raise FormatError(_("The file is damaged or is not a workbook"))
    sheets = []
    for t in body.findall(_q("table:table")):
        s = Sheet((t.get(_q("table:name")) or "Sheet")[:31])
        sheets.append(s)
        c = 0
        for col in t.iter(_q("table:table-column")):
            n = int(col.get(_q("table:number-columns-repeated"), "1"))
            st = styles.get(col.get(_q("table:style-name")))
            w = _ods_width(st[1]) if st else None
            for i in range(c, min(c + n, 300)):
                if w and w != DEFAULT_WIDTH:
                    s.widths[i] = w
                if col.get(_q("table:visibility")) == "collapse":
                    s.hidden_cols |= {i}
            c += n
        r = 0
        for row in t.iter(_q("table:table-row")):
            n = int(row.get(_q("table:number-rows-repeated"), "1"))
            line = _ods_row(row, r, s, styles)
            if line:
                for i in range(min(n, 5000)):
                    for c, cell in line:
                        if r + i < MAX_ROWS and c < MAX_COLS:
                            s.cells[r + i, c] = cell
            if row.get(_q("table:visibility")) in ("collapse", "filter") and n < 100000:
                s.hidden_rows |= set(range(r, r + n))
            r += n
    if not sheets:
        raise FormatError(_("There are no sheets with cells in this file"))
    book.sheets, book.active = tuple(sheets), 0
    _ods_frozen_in(book, z)
    for d in body.iter(_q("table:named-range")):
        name, ref = d.get(_q("table:name")), d.get(_q("table:cell-range-address"))
        if name and ref:
            try:
                book.names[name.lower()] = _ods_formula_in("of:=[" + ref + "]")
                book.labels[name.lower()] = name
            except FormulaError:
                pass
    lost = []
    if any(n.startswith("Object") for n in z.namelist()):
        lost.append(_("charts"))
    if any(n.startswith("Pictures/") for n in z.namelist()):
        lost.append(_("pictures"))
    book.lossy = ", ".join(lost) or False


_CONFIG = "urn:oasis:names:tc:opendocument:xmlns:config:1.0"


def _ods_frozen_in(book, z):
    """Rows and columns that stay in place are kept in the settings of the file."""
    try:
        root = ET.fromstring(z.read("settings.xml"))
    except (KeyError, ET.ParseError):
        return
    for el in root.iter("{%s}config-item-map-entry" % _CONFIG):
        s = book.find(el.get("{%s}name" % _CONFIG) or "")
        if s is None:
            continue
        v = {i.get("{%s}name" % _CONFIG): (i.text or "").strip() for i in el.findall("{%s}config-item" % _CONFIG)}
        r, c = [int(v[n + "SplitPosition"]) if v.get(n + "SplitMode") == "2" and v.get(n + "SplitPosition", "").isdigit() else 0
                for n in ("Vertical", "Horizontal")]
        s.freeze = r, c


def _ods_frozen_out(book):
    def item(name, kind, v):
        return '<config:config-item config:name="%s" config:type="%s">%s</config:config-item>' % (name, kind, v)
    tables = []
    for s in book.sheets:
        r, c = s.freeze
        if r or c:
            tables.append('<config:config-item-map-entry config:name=%s>%s</config:config-item-map-entry>' % (quoteattr(s.name), "".join((
                item("HorizontalSplitMode", "short", 2 if c else 0), item("VerticalSplitMode", "short", 2 if r else 0),
                item("HorizontalSplitPosition", "int", c), item("VerticalSplitPosition", "int", r),
                item("ActiveSplitRange", "short", 3 if r and c else 1 if c else 2), item("PositionRight", "int", c),
                item("PositionBottom", "int", r)))))
    if not tables:
        return None
    return ('<?xml version="1.0" encoding="UTF-8"?>\n<office:document-settings xmlns:office="%s" xmlns:config="%s" '
            'xmlns:ooo="http://openoffice.org/2004/office" office:version="1.2"><office:settings>'
            '<config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views">'
            '<config:config-item-map-entry>%s<config:config-item-map-named config:name="Tables">%s</config:config-item-map-named>'
            '</config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set></office:settings>'
            '</office:document-settings>' % (_NS["office"], _CONFIG, item("ViewId", "string", "view1"), "".join(tables)))


def _ods_style_in(st):
    s = PLAIN
    p = st.find(_q("style:text-properties"))
    if p is not None:
        s = s._replace(bold=p.get(_q("fo:font-weight")) == "bold", italic=p.get(_q("fo:font-style")) == "italic",
                       underline=p.get(_q("style:text-underline-style"), "none") != "none",
                       color=_hue(p.get(_q("fo:color"), ""), False))
    p = st.find(_q("style:table-cell-properties"))
    if p is not None:
        s = s._replace(fill=_hue(p.get(_q("fo:background-color"), ""), True), wrap=p.get(_q("fo:wrap-option")) == "wrap")
    p = st.find(_q("style:paragraph-properties"))
    if p is not None:
        s = s._replace(align={"center": "c", "end": "r", "right": "r", "start": "l", "left": "l"}.get(
            p.get(_q("fo:text-align"))))
    return s


def _ods_width(st):
    p = st.find(_q("style:table-column-properties"))
    m = re.match(r"([\d.]+)(cm|in|mm|pt)", p.get(_q("style:column-width"), "")) if p is not None else None
    if not m:
        return None
    cm = float(m.group(1)) * {"cm": 1, "in": 2.54, "mm": 0.1, "pt": 0.0353}[m.group(2)]
    return max(1, min(int(round(cm / 0.2)), 200))


def _ods_row(row, r, s, styles):
    line, c = [], 0
    for x in row:
        if x.tag not in (_q("table:table-cell"), _q("table:covered-table-cell")):
            continue
        n = int(x.get(_q("table:number-columns-repeated"), "1"))
        st = styles.get(x.get(_q("table:style-name")))
        style = st[0] if st else PLAIN
        v, fmt, is_text = _ods_value(x)
        if fmt:
            style = style._replace(fmt=fmt)
        if v is not None or style != PLAIN and n < 200:
            line += [(c + i, Cell(v, style, is_text)) for i in range(min(n, 300))]
        note = x.find(_q("office:annotation"))
        if note is not None:
            s.notes[r, c] = "\n".join("".join(p.itertext()) for p in note.findall(_q("text:p")))
        cs = int(x.get(_q("table:number-columns-spanned"), "1"))
        rs = int(x.get(_q("table:number-rows-spanned"), "1"))
        if cs > 1 or rs > 1:
            s.merges += ((r, c, r + rs - 1, c + cs - 1),)
        c += n
    return line


def _ods_value(x):
    kind = x.get(_q("office:value-type"))
    raw = x.get(_q("office:value"))
    fmt = v = None
    if kind in ("float", "percentage", "currency") and raw is not None:
        v = float(raw)
        v = int(v) if v.is_integer() and abs(v) < 1e15 else v
        shown = "".join("".join(p.itertext()) for p in x.findall(_q("text:p")))
        fmt = _seen_format(shown, kind)
    elif kind == "date":
        d = x.get(_q("office:date-value"), "")
        try:
            d = datetime.datetime.fromisoformat(d[:26])
            v = numfmt.to_serial(d)
            v = int(v) if v == int(v) else v
            fmt = "dd.mm.yyyy" + (" hh:mm" if "T" in x.get(_q("office:date-value")) and v != int(v) else "")
        except ValueError:
            v = d
    elif kind == "time":
        m = re.match(r"PT(\d+)H(\d+)M(\d+)", x.get(_q("office:time-value"), ""))
        if m:
            v = (int(m.group(1)) * 3600 + int(m.group(2)) * 60 + int(m.group(3))) / 86400
            fmt = "hh:mm" if v < 1 else "[h]:mm"
    elif kind == "boolean":
        v = x.get(_q("office:boolean-value")) == "true"
    elif kind == "string" or x.find(_q("text:p")) is not None:
        v = "\n".join(_ods_text(p) for p in x.findall(_q("text:p")))
    f = x.get(_q("table:formula"))
    if f:
        try:
            return _ods_formula_in(f), fmt, False
        except FormulaError:
            pass
    return v, fmt, isinstance(v, str) and v.startswith("=")


def _ods_text(p):
    out = [p.text or ""]
    for e in p:
        if e.tag == _q("text:s"):
            out.append(" " * int(e.get(_q("text:c"), "1")))
        elif e.tag == _q("text:tab"):
            out.append("\t")
        elif e.tag == _q("text:line-break"):
            out.append("\n")
        else:
            out.append(_ods_text(e))
        out.append(e.tail or "")
    return "".join(out)


def _seen_format(shown, kind):
    """The number format, guessed from what the other program showed."""
    m = re.search(r"\d[\d \u00a0\u202f.,]*", shown)
    if not m:
        return "0%" if kind == "percentage" else None
    num = m.group().rstrip(" \u00a0\u202f")
    d = re.search(r"[.,](\d{1,2}|\d{4,})$", num)
    code = "#,##0" if re.search(r"\d[ \u00a0\u202f,]\d{3}", num) else "0"
    code += "." + "0" * len(d.group(1)) if d else ""
    if kind == "percentage":
        return code + "%"
    if kind == "currency":
        sym = re.sub(r"[-\d\s.,\u00a0\u202f]", "", shown)[:3] or numfmt.currency()
        return numfmt.currency_code(sym, len(d.group(1)) if d else 0)
    return code if d or "," in code else None


def _ods_formula_in(f):
    """of:=SUM([.A1:.B2];[$Sheet2.C3]) -> =SUM(A1:B2,Sheet2!C3)"""
    f = re.sub(r"^(?:of|oooc|msoxl):", "", f)

    def ref(m):
        parts = m.group(1).split(":")
        sheet, out = None, []
        for p in parts:
            name, _dot, cell = p.rpartition(".")
            name = name.lstrip("$")
            if name.startswith("'"):
                name = name[1:-1].replace("''", "'")
            if name and sheet is None:
                sheet = name
            out.append(cell)
        return (quote_sheet(sheet) + "!" if sheet else "") + ":".join(out)
    out = []
    for part in re.split(r'("(?:[^"]|"")*")', f):
        if not part.startswith('"'):
            part = re.sub(r"\[([^\]]+)\]", ref, part)
            part = re.sub(r"\{[^}]*\}", lambda m: m.group().replace(";", ",").replace("|", ";"), part) \
                if "{" in part else part
            part = re.sub(r";(?![^{]*\})", ",", part)
            part = part.replace("COM.MICROSOFT.", "").replace("ORG.LIBREOFFICE.", "")
        out.append(part)
    f = "".join(out)
    parse(f)
    return f


def _ods_formula_out(f):
    out, depth = [], 0
    for kind, s, _p in tokens(f[1:]):
        if kind == "ref":
            head, bang, ref = s.rpartition("!")
            parts = ref.split(":")
            if re.match(r"\$?[A-Za-z]+$", parts[0]):            # A:C
                parts = [parts[0] + "1", parts[1] + str(MAX_ROWS)]
            elif re.match(r"\$?\d+$", parts[0]):
                parts = ["A" + parts[0], "XFD" + parts[1]]
            s = "[" + ("$" + head if bang else "") + "." + ":.".join(parts) + "]"
        elif kind == "func" and s.upper() in NEW_IN_2010 and s.upper() in ("IFS", "SWITCH", "TEXTJOIN", "CONCAT",
                                                                           "MAXIFS", "MINIFS"):
            s = "COM.MICROSOFT." + s
        elif kind == "op":
            depth += {"{": 1, "}": -1}.get(s, 0)
            s = (";" if s == "," else "|" if s == ";" else s) if depth else ";" if s == "," else s
        out.append(s)
    return "of:=" + "".join(out)


def _ods_number_style(name, code):
    """A data style of ODF for a number format, or None for the usual one."""
    if not code or code == "@":
        return None
    sec = numfmt._sections(code)[0]
    out = []
    if sec.kind == "date":
        clock = False
        tag = "date" if any(t == "date" and x[0] in "yd" for t, x in sec.items) else "time"
        for i, (t, x) in enumerate(sec.items):
            if t in ("lit", "num"):
                out.append("<number:text>%s</number:text>" % escape(x))
            elif t == "ampm":
                out.append("<number:am-pm/>")
            elif t in ("date", "elapsed"):
                later = next((y for k, y in sec.items[i + 1:] if k == "date"), "")
                long_ = ' number:style="long"' if len(x) in (2, 4) else ""
                if x[0] == "m" and (clock or later.startswith("s")):
                    out.append("<number:minutes%s/>" % long_)
                elif x[0] == "m":
                    out.append("<number:month%s%s/>" % (long_, ' number:textual="true"' if len(x) > 2 else ""))
                elif x[0] == "d" and len(x) > 2:
                    out.append("<number:day-of-week%s/>" % long_)
                else:
                    out.append("<number:%s%s/>" % ({"y": "year", "d": "day", "h": "hours", "s": "seconds"}[x[0]], long_))
                clock = x[0] == "h"
        extra = ' number:truncate-on-overflow="false"' if sec.elapsed else ""
        return '<number:%s-style style:name="%s"%s>%s</number:%s-style>' % (tag, name, extra, "".join(out), tag)
    if sec.kind != "number" or sec.fraction:
        return None
    num = '<number:number number:decimal-places="%d" number:min-integer-digits="%d"%s/>' % (
        len(sec.frac), max(1, sec.whole.count("0")), ' number:grouping="true"' if sec.comma else "")
    done = False
    for t, x in sec.items:
        if t == "lit" or t == "num" and x == "%":
            out.append("<number:text>%s</number:text>" % escape(x))
        elif t == "num" and not done:
            out.append(num)
            done = True
    tag = "percentage" if sec.percent else "number"
    return '<number:%s-style style:name="%s">%s</number:%s-style>' % (tag, name, "".join(out), tag)


def dump_ods(book):
    auto, styles, widths, numbers = [], {}, {}, {}

    def style_of(s):
        s = s._replace(extra=None)
        if s == PLAIN:
            return ""
        name = styles.get(s)
        if name is None:
            name = styles[s] = "ce%d" % (len(styles) + 1)
            data = numbers.get(s.fmt)
            if data is None:
                xml = _ods_number_style("N%d" % (len(numbers) + 100), s.fmt)
                data = numbers[s.fmt] = "N%d" % (len(numbers) + 100) if xml else ""
                if xml:
                    auto.append(xml)
            text = "".join(a for on, a in (
                (s.bold, ' fo:font-weight="bold"'), (s.italic, ' fo:font-style="italic"'),
                (s.underline, ' style:text-underline-style="solid"'),
                (s.color, ' fo:color="#%s"' % FONT_RGB.get(s.color, ""))) if on)
            cell = "".join(a for on, a in ((s.fill, ' fo:background-color="#%s"' % FILL_RGB.get(s.fill, "")),
                                           (s.wrap, ' fo:wrap-option="wrap"'),
                                           (s.border, ' fo:border="0.5pt solid #a0a0a0"')) if on)
            auto.append('<style:style style:name="%s" style:family="table-cell" style:parent-style-name="Default"%s>'
                        '<style:table-cell-properties%s/><style:paragraph-properties%s/><style:text-properties%s/>'
                        '</style:style>' % (name, ' style:data-style-name="%s"' % data if data else "", cell,
                                            ' fo:text-align="%s"' % {"l": "start", "c": "center", "r": "end"}[s.align]
                                            if s.align else "", text))
        return ' table:style-name="%s"' % name

    def width_of(w):
        if w not in widths:
            widths[w] = "co%d" % w
            auto.append('<style:style style:name="co%d" style:family="table-column"><style:table-column-properties '
                        'style:column-width="%.2fcm"/></style:style>' % (w, w * 0.2))
        return widths[w]
    body = []
    for s in book.sheets:
        h, w = s.size()
        for r, c in [m[2:] for m in s.merges] + list(s.notes):       # these can lie on empty cells
            h, w = max(h, r + 1), max(w, c + 1)
        body.append('<table:table table:name=%s>' % quoteattr(s.name))
        for c in range(max(w, 1)):
            body.append('<table:table-column table:style-name="%s"%s/>' % (
                width_of(s.widths.get(c, DEFAULT_WIDTH)),
                ' table:visibility="collapse"' if c in s.hidden_cols else ""))
        for r in range(max(h, 1)):
            body.append("<table:table-row%s>" % (' table:visibility="collapse"' if r in s.hidden_rows else ""))
            empty = 0
            for c in range(w):
                cell = s.cells.get((r, c))
                m = s.merged(r, c)
                if cell is None and (r, c) not in s.notes and m is None:
                    empty += 1
                    continue
                if empty:
                    body.append('<table:table-cell table:number-columns-repeated="%d"/>' % empty)
                    empty = 0
                body.append(_ods_cell(book, s, r, c, cell or Cell(), m, style_of))
            if empty or not w:
                body.append('<table:table-cell table:number-columns-repeated="%d"/>' % max(empty, 1))
            body.append("</table:table-row>")
        body.append("</table:table>")
    if book.names:
        body.append("<table:named-expressions>")
        for key, target in book.names.items():
            try:
                ref = _ods_formula_out(target)[4:]
            except FormulaError:
                continue
            if ref.startswith("[") and ref.count("[") == 1:
                body.append('<table:named-range table:name=%s table:base-cell-address="$%s.$A$1" '
                            'table:cell-range-address=%s/>' % (quoteattr(book.labels[key]), quote_sheet(
                                book.sheets[0].name), quoteattr(ref[1:-1])))
        body.append("</table:named-expressions>")
    ns = " ".join('xmlns:%s="%s"' % p for p in _NS.items())
    content = ('<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content %s office:version="1.2">'
               '<office:automatic-styles>%s</office:automatic-styles><office:body><office:spreadsheet>%s'
               '</office:spreadsheet></office:body></office:document-content>' % (ns, "".join(auto), "".join(body)))
    kind = "application/vnd.oasis.opendocument.spreadsheet"
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(zipfile.ZipInfo("mimetype"), kind)       # first and not compressed
        z.writestr("content.xml", content)
        frozen = _ods_frozen_out(book)
        if frozen:
            z.writestr("settings.xml", frozen)
        z.writestr("META-INF/manifest.xml", '<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest '
                   'xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">'
                   '<manifest:file-entry manifest:full-path="/" manifest:media-type="%s"/><manifest:file-entry '
                   'manifest:full-path="content.xml" manifest:media-type="text/xml"/>%s</manifest:manifest>' % (
                       kind, '<manifest:file-entry manifest:full-path="settings.xml" manifest:media-type="text/xml"/>' if frozen else ""))
    return out.getvalue()


def _ods_cell(book, s, r, c, cell, merged, style_of):
    attrs = style_of(cell.style)
    v = book.value(r, c, s)
    if cell.is_formula:
        try:
            attrs += " table:formula=%s" % quoteattr(_ods_formula_out(cell.v))
        except FormulaError:
            pass
    text = book.shown(s, r, c)[0]
    if isinstance(v, bool):
        attrs += ' office:value-type="boolean" office:boolean-value="%s"' % str(v).lower()
    elif type(v) in (int, float):
        fmt = cell.style.fmt
        done = False
        if numfmt.is_date_code(fmt):
            sec = numfmt._sections(fmt)[0]
            try:
                if any(t == "date" and x[0] in "yd" for t, x in sec.items) and v >= 1:
                    attrs += ' office:value-type="date" office:date-value="%s"' % numfmt.from_serial(v).isoformat()
                else:
                    t = round(v * 86400)
                    attrs += ' office:value-type="time" office:time-value="PT%02dH%02dM%02dS"' % (
                        t // 3600, t // 60 % 60, t % 60)
                done = True
            except ValueError:
                pass
        if not done:
            attrs += ' office:value-type="%s" office:value="%r"' % ("percentage" if fmt and "%" in fmt else "float", v)
    elif v is not None:
        attrs += ' office:value-type="string"'
        text = v.code if isinstance(v, XlError) else v
    tag = "table:table-cell"
    if merged:
        if merged[:2] == (r, c):
            attrs += ' table:number-columns-spanned="%d" table:number-rows-spanned="%d"' % (
                merged[3] - merged[1] + 1, merged[2] - merged[0] + 1)
        else:
            tag = "table:covered-table-cell"
    inner = ""
    if (r, c) in s.notes:
        inner += "<office:annotation>%s</office:annotation>" % _ods_paras(s.notes[r, c])
    if v is not None:
        inner += _ods_paras(text)
    return "<%s%s>%s</%s>" % (tag, attrs, inner, tag)


def _ods_paras(text):
    out = []
    for line in _BAD_XML.sub("", text).split("\n"):
        line = escape(line).replace("\t", "<text:tab/>")
        line = re.sub(r"^ | (?= )| $", "<text:s/>", line)
        out.append("<text:p>%s</text:p>" % line)
    return "".join(out)


assert set(COLORS) == set(FONT_RGB) == set(FILL_RGB)
