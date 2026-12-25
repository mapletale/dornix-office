"""Tables in the older text formats: SYLK (.slk), DIF, and the XML of Excel 2002-2003."""

import datetime
import re

from ded import encodings
from ded.i18n import _

from . import numfmt
from .base import FormatError
from .formula import ERRORS, MAX_COLS, MAX_ROWS, VALUE, col_name
from .sheet import PLAIN, Cell, Sheet
from .sheetio import _hue

_PLACE = r"(?:R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?)"
_R1C1 = re.compile(r"\"[^\"]*\"|'(?:[^']|'')*'!?|(?<![\w.])" + _PLACE + r"(?![\w(.])|(?<![\w.\]])([RC])(\[-?\d+\]|\d+)?"
                   r"(?::[RC](\[-?\d+\]|\d+)?)?(?![\w(.!])|[^\W\d][\w.]*", re.I)


def _axis(spec, own, name, limit):
    """One half of a place: "3" is fixed, "[3]" is counted from the cell, "" is the cell's own."""
    if not spec:
        return name(own)
    if spec[0] == "[":
        return name((own + int(spec[1:-1])) % limit)
    return "$" + name(min(int(spec), limit) - 1)


def a1(formula, r, c):
    """A formula with places like R1C1 and R[-1]C as one with places like A1."""
    def row(n):
        return str(n + 1)

    def change(m):
        t = m.group(0)
        if t[0] in "\"'":
            return t
        if m.group(3):                                      # whole rows or columns
            line = m.group(3).upper() == "R"
            own, name, limit = (r, row, MAX_ROWS) if line else (c, col_name, MAX_COLS)
            first = _axis(m.group(4), own, name, limit)
            return first + ":" + (_axis(m.group(5), own, name, limit) if ":" in t else first)
        if re.match(_PLACE + "$", t, re.I):
            return _axis(m.group(2), c, col_name, MAX_COLS) + _axis(m.group(1), r, row, MAX_ROWS)
        return t
    return _R1C1.sub(change, formula)


def _number(t):
    try:
        v = float(t)
    except ValueError:
        return None
    return int(v) if abs(v) < 1e15 and v == int(v) else v


def _named(book):
    name = re.sub(r"[\[\]:*?/\\]", " ", book.name.rsplit(".", 1)[0])[:31] if book.path else ""
    return name if name.strip() and not book.bad_name(name) else _("Sheet%d") % 1


# ================================================================ SYLK
_SYLK = {"A": "\u0300", "B": "\u0301", "C": "\u0302", "D": "\u0303", "H": "\u0308", "J": "\u030a", "K": "\u0327"}


def _sylk_text(t):
    import unicodedata
    t = re.sub(r"\x1bN([A-DHJK])(.)", lambda m: unicodedata.normalize("NFC", m.group(2) + _SYLK[m.group(1)]), t)
    t = re.sub(r"\x1b([ -/])([0-?])", lambda m: bytes([(ord(m.group(1)) - 32) * 16 + ord(m.group(2)) - 48]).decode("cp1252", "replace"), t)
    return t.replace("\x1b :", "\n")


def load_sylk(book, data):
    try:
        text = data.decode("utf-8")
    except UnicodeDecodeError:
        text = encodings.decode(data)[0]
    s = Sheet(_named(book))
    formats, names = [], {}
    r = c = 0
    columns, looks = {}, {}
    ready = "CALCOOO" in text[:40]          # LibreOffice writes places like A1
    for line in re.split(r"\r\n|\r|\n", text):
        parts = [p.replace("\0", ";") for p in line.replace(";;", "\0").split(";")]
        kind, fields = parts[0], [(p[:1], p[1:]) for p in parts[1:] if p]
        if kind == "P":
            formats += [None if v == "General" else _sylk_text(v) for k, v in fields if k == "P"]
            continue
        if kind == "NN":
            got = dict(fields)
            if "N" in got and "E" in got:
                names[got["N"]] = "=" + a1(got["E"], 0, 0)
            continue
        if kind not in ("C", "F"):
            continue
        value = formula = base = None
        look = {}
        for k, v in fields:
            if k == "Y" and v.isdigit():
                r = int(v) - 1
            elif k == "X" and v.isdigit():
                c = int(v) - 1
            elif kind == "C" and k == "K":
                value = v
            elif kind == "C" and k == "E":
                formula = v
            elif kind == "C" and k in "RC" and v.isdigit():     # the formula of another cell
                base = dict(base or {}, **{k: int(v) - 1})
            elif kind == "F" and k == "P" and v.isdigit() and int(v) < len(formats):
                look["fmt"] = formats[int(v)]
            elif kind == "F" and k == "F" and len(v) >= 2:
                look["align"] = {"C": "c", "L": "l", "R": "r"}.get(v[-1])
                digits = re.sub(r"\D", "", v[1:-1]) or "0"
                fmt = {"F": "0", "$": "#,##0", "%": "0", "E": "0"}.get(v[0])
                if fmt and "fmt" not in look:
                    look["fmt"] = fmt + ("." + "0" * min(int(digits), 15) if int(digits) else "") + {"%": "%", "E": "E+00"}.get(v[0], "")
            elif kind == "F" and k == "S":
                look["bold"], look["italic"] = "D" in v, "I" in v
            elif kind == "F" and k == "W":
                got = v.split()
                if len(got) == 3 and all(x.isdigit() for x in got):
                    for i in range(int(got[0]) - 1, min(int(got[1]), 300)):
                        s.widths[i] = max(1, min(int(got[2]), 200))
        if not (0 <= r < MAX_ROWS and 0 <= c < MAX_COLS):
            continue
        if kind == "F":
            keys = dict(fields)
            if "R" in keys or "W" in keys and "X" not in keys:
                continue
            if "C" in keys and keys["C"].isdigit():
                columns[int(keys["C"]) - 1] = look
            elif "X" in keys or "Y" in keys or look:
                looks[r, c] = look
                old = s.cells.get((r, c))
                if old is not None:
                    s.cells[r, c] = Cell(old.v, old.style._replace(**look), old.text)
            continue
        v = None
        if value is not None:
            if value[:1] == '"':
                v = _sylk_text(value[1:-1] if value.endswith('"') and len(value) > 1 else value[1:])
            elif value in ("TRUE", "FALSE"):
                v = value == "TRUE"
            else:
                v = ERRORS.get(value) or _number(value)
                v = value if v is None else v
        if formula is None and base is not None:
            other = s.cells.get((base.get("R", r), base.get("C", c)))
            if other is not None and other.is_formula:
                from .formula import shift
                formula = shift(other.v, r - base.get("R", r), c - base.get("C", c))
        elif formula is not None:
            formula = "=" + _sylk_text(formula if ready else a1(formula, r, c))
        look = looks.get((r, c), columns.get(c, {}))
        style = PLAIN._replace(**look) if look else PLAIN
        if formula:
            s.known[r, c] = formula, v
            s.cells[r, c] = Cell(formula, style)
        elif v is not None:
            s.cells[r, c] = Cell(v, style, isinstance(v, str) and v.startswith("="))
    book.sheets, book.active = (s,), 0
    for name, target in names.items():
        book.names[name.lower()], book.labels[name.lower()] = target, name
    return []


# ================================================================ DIF
def load_dif(book, data):
    lines = re.split(r"\r\n|\r|\n", encodings.decode(data)[0].lstrip("\ufeff"))
    s = Sheet(_named(book))
    i, n = 0, len(lines)
    while i < n and lines[i].strip().upper() != "DATA":
        i += 3
    i += 3
    r, c = -1, 0
    while i + 1 < n:
        kind, _comma, number = lines[i].partition(",")
        text = lines[i + 1].strip()
        kind = kind.strip()
        i += 2
        if kind == "-1":
            if text.upper() == "EOD":
                break
            r, c = r + 1, 0
            continue
        v = None
        if kind == "0":
            v = {"TRUE": True, "FALSE": False, "NA": ERRORS["#N/A"], "ERROR": VALUE}.get(text.upper())
            if v is None:
                v = _number(number.strip().replace(",", "."))
        elif kind == "1":
            if text[:1] == '"':
                while not (len(text) > 1 and text.endswith('"')) and i < n:     # a text of several lines
                    text += "\n" + lines[i]
                    i += 1
                text = text[1:-1].replace('""', '"')
            v = text or None
        if v is not None and 0 <= r < MAX_ROWS and c < MAX_COLS:
            s.cells[r, c] = Cell(v, PLAIN, isinstance(v, str) and v.startswith("="))
        c += 1
    if r < 0:
        raise FormatError(_("The file is damaged or is not a workbook"))
    book.sheets, book.active = (s,), 0
    return []


# ================================================================ XML of Excel 2002-2003
_SS = "{urn:schemas-microsoft-com:office:spreadsheet}"
_NAMED = {"General Number": None, "General": None, "General Date": "dd/mm/yyyy hh:mm", "Long Date": "d mmmm yyyy", "Medium Date": "dd-mmm-yy",
          "Short Date": "dd/mm/yyyy", "Long Time": "hh:mm:ss", "Medium Time": "hh:mm AM/PM", "Short Time": "hh:mm",
          "Currency": "#,##0.00", "Fixed": "0.00", "Standard": "#,##0.00", "Percent": "0.00%", "Scientific": "0.00E+00"}


def load_xml2003(book, root):
    looks = {None: PLAIN}
    raw = {}
    for st in root.iter(_SS + "Style"):
        parts = dict(raw.get(st.get(_SS + "Parent") or "Default", {}))
        for el in st:
            parts[el.tag[len(_SS):]] = el
        raw[st.get(_SS + "ID")] = parts
    for key, parts in raw.items():
        font, back, side, fmt = (parts.get(k) for k in ("Font", "Interior", "Alignment", "NumberFormat"))
        style = PLAIN
        if font is not None:
            style = style._replace(bold=font.get(_SS + "Bold") == "1", italic=font.get(_SS + "Italic") == "1",
                                   underline=(font.get(_SS + "Underline") or "None") != "None",
                                   color=_hue(font.get(_SS + "Color") or "", False))
        if back is not None and back.get(_SS + "Pattern") not in (None, "None"):
            style = style._replace(fill=_hue(back.get(_SS + "Color") or "", True))
        if side is not None:
            style = style._replace(align={"Left": "l", "Center": "c", "Right": "r"}.get(side.get(_SS + "Horizontal")),
                                   wrap=side.get(_SS + "WrapText") == "1")
        if fmt is not None and fmt.get(_SS + "Format"):
            f = fmt.get(_SS + "Format")
            style = style._replace(fmt=_NAMED.get(f, f))
        if len(parts.get("Borders", ())):
            style = style._replace(border=True)
        looks[key] = style
    sheets, lost = [], set()

    def size(el, key, default=0):
        v = el.get(_SS + key) or ""
        return int(v) if v.isdigit() else default
    for ws in root.findall(_SS + "Worksheet"):
        s = Sheet((ws.get(_SS + "Name") or _("Sheet%d") % (len(sheets) + 1))[:31])
        sheets.append(s)
        table = ws.find(_SS + "Table")
        if table is None:
            continue
        col_styles = {}
        r = c = 0
        for el in table:
            tag = el.tag[len(_SS):]
            if tag == "Column":
                c = size(el, "Index", c + 1) - 1
                n = size(el, "Span") + 1
                for i in range(c, min(c + n, 300)):
                    try:
                        s.widths[i] = max(1, min(int(float(el.get(_SS + "Width")) / 5.6), 200))
                    except (TypeError, ValueError):
                        pass
                    if el.get(_SS + "Hidden") == "1":
                        s.hidden_cols |= {i}
                    col_styles[i] = el.get(_SS + "StyleID")
                c += n
            if tag != "Row":
                continue
            r = size(el, "Index", r + 1) - 1
            if r >= MAX_ROWS:
                break
            if el.get(_SS + "Hidden") == "1":
                s.hidden_rows |= set(range(r, r + size(el, "Span") + 1))
            at = 0
            for x in el.findall(_SS + "Cell"):
                at = size(x, "Index", at + 1) - 1
                if at >= MAX_COLS:
                    break
                across, down = size(x, "MergeAcross"), size(x, "MergeDown")
                if across or down:
                    s.merges += ((r, at, r + down, at + across),)
                style = looks.get(x.get(_SS + "StyleID") or el.get(_SS + "StyleID") or col_styles.get(at), looks.get("Default", PLAIN))
                d = next((k for k in x if k.tag.endswith("}Data")), None)
                v, text = None, "".join(d.itertext()) if d is not None else ""
                if d is not None:
                    kind = d.get(_SS + "Type")
                    if kind == "Number":
                        v = _number(text)
                    elif kind == "Boolean":
                        v = text.strip() == "1"
                    elif kind == "Error":
                        v = ERRORS.get(text.strip(), VALUE)
                    elif kind == "DateTime":
                        try:
                            when = datetime.datetime.strptime(text.strip()[:19], "%Y-%m-%dT%H:%M:%S")
                            v = numfmt.to_serial(when)
                            v = int(v) if v == int(v) else v
                            if style.fmt is None:
                                style = style._replace(fmt="dd/mm/yyyy" if type(v) is int else "dd/mm/yyyy hh:mm")
                        except ValueError:
                            v = text
                    v = text.replace("\r\n", "\n") or None if v is None else v
                note = x.find(_SS + "Comment")
                if note is not None:
                    s.notes[r, at] = "".join(note.itertext()).strip()
                f = x.get(_SS + "Formula")
                if f:
                    if x.get(_SS + "ArrayRange"):
                        lost.add("arrays")
                    f = f if f.startswith("=") else "=" + f
                    f = a1(f, r, at)
                    s.known[r, at] = f, v
                    s.cells[r, at] = Cell(f, style)
                elif v is not None or style != PLAIN:
                    s.cells[r, at] = Cell(v, style, isinstance(v, str) and v.startswith("="))
                at += across + 1
            r += size(el, "Span") + 1
    if not sheets:
        raise FormatError(_("There are no sheets with cells in this file"))
    book.sheets, book.active = tuple(sheets), 0
    for d in root.findall("%sNames/%sNamedRange" % (_SS, _SS)):
        name, target = d.get(_SS + "Name"), d.get(_SS + "RefersTo") or ""
        if name and target.startswith("=") and not name.startswith("_"):
            book.names[name.lower()], book.labels[name.lower()] = a1(target, 0, 0), name
    return sorted(lost)
