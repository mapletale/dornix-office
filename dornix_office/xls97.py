"""Old Excel workbooks (.xls, .xlt): Excel 2.0 - 2003. xlrd reads the values and the looks; the text
of the formulas, which it leaves out, is read here."""

import io
import re
import struct

from ded.i18n import _

from . import oldfile
from .base import FormatError
from .biff import BUILT_IN, Decoder, Unreadable, unicode_string
from .formula import ERRORS, VALUE
from .sheet import PLAIN, Cell, Sheet


def workbook_stream(data):
    """The records of the workbook; a very old file has nothing but them."""
    if data[:8] != oldfile.OLE:
        return data
    ole = oldfile.streams(data)
    return ole.get("workbook") or ole.get("book") or b""


def _open(content, looks):
    """xlrd stops at the first strange place, so what it may do without is taken away from it."""
    import xlrd
    from xlrd import book as inside, sheet as page

    class Patient(page.Sheet):
        def handle_note(self, data, txos):
            try:
                return super().handle_note(data, txos)
            except (AssertionError, struct.error, IndexError):
                return None

    saved = page.Sheet, inside.evaluate_name_formula
    page.Sheet, inside.evaluate_name_formula = Patient, lambda *_a, **_k: None      # names are read here
    try:
        return xlrd.open_workbook(file_contents=content, formatting_info=looks, logfile=io.StringIO())
    finally:
        page.Sheet, inside.evaluate_name_formula = saved


def _mended(stream):
    """The records up to the place where the file is cut off."""
    end = 0
    for pos, _op, x in _records(stream):
        end = pos + 4 + len(x)
    return stream[:end] + b"\x0a\0\0\0" * 2


def load(book, data):
    import xlrd
    stream = workbook_stream(data)
    if not stream:
        raise FormatError(_("The file is damaged or is not a workbook"))
    wb = None
    error = None
    for content, looks in ((stream, True), (data, True), (stream, False), (_mended(stream), True)):
        try:
            wb = _open(content, looks)
            break
        except Exception as e:          # xlrd stops with any error at the first strange place
            error = error or e
            if "crypt" in str(e):
                raise FormatError(_("The file is protected by a password of another program"))
    if wb is None:
        raise FormatError(_("The file is damaged or is not a workbook") + "\n%s" % (str(error)[:200] or type(error).__name__))
    try:
        formulas, names, kinds = _formulas(stream, wb)
    except (struct.error, IndexError, ValueError):
        formulas, names, kinds = {}, {}, set()
    styles, sheets, lost = {}, [], set(kinds)
    for n in range(wb.nsheets):
        x = wb.sheet_by_index(n)
        s = Sheet(x.name)
        sheets.append(s)
        own = formulas.get(n, {})
        for r in range(x.nrows):
            kinds_, values = x.row_types(r), x.row_values(r)
            for c, (t, v) in enumerate(zip(kinds_, values)):
                f = own.get((r, c))
                if t == 0 and f is None:
                    continue
                style = PLAIN
                if x.formatting_info:
                    key = x.cell_xf_index(r, c)
                    style = styles.get(key)
                    if style is None:
                        style = styles[key] = _style(wb, key)
                if t == 6 and style == PLAIN and f is None:
                    continue
                if t == 1:
                    v = v or (None if f is None else "")
                elif t in (2, 3):
                    v = 0 if v != v else v          # not a number at all
                    v = int(v) if abs(v) < 1e15 and v == int(v) else v
                    if t == 3 and wb.datemode and f is None:
                        v += 1462               # the calendar of old Macs
                elif t == 4:
                    v = bool(v)
                elif t == 5:
                    v = ERRORS.get(xlrd.error_text_from_code.get(v), VALUE)
                else:
                    v = None
                if f is not None:
                    s.known[r, c] = f, v
                    s.cells[r, c] = Cell(f, style)
                else:
                    s.cells[r, c] = Cell(v, style, isinstance(v, str) and v.startswith("="))
        if x.formatting_info:
            for c, info in x.colinfo_map.items():
                if c < 256:
                    if info.hidden:
                        s.hidden_cols |= {c}
                    else:
                        s.widths[c] = max(1, min(int(round(info.width / 256)), 200))
            s.hidden_rows = frozenset(r for r, info in x.rowinfo_map.items() if info.hidden)
            s.merges = tuple((r1, c1, r2 - 1, c2 - 1) for r1, r2, c1, c2 in x.merged_cells if r2 > r1 and c2 > c1)
            for (r, c), note in x.cell_note_map.items():
                s.notes[r, c] = note.text
            if x.panes_are_frozen and x.has_pane_record:
                s.freeze = x.horz_split_pos, x.vert_split_pos
        s.keep = {"state": ("visible", "hidden", "veryHidden")[min(2, x.visibility)]}
    if not sheets:
        raise FormatError(_("There are no sheets with cells in this file"))
    book.sheets, book.active = tuple(sheets), 0
    shown = next((i for i in range(len(sheets)) if wb.sheet_by_index(i).sheet_visible and wb.sheet_by_index(i).sheet_selected), None)
    book.active = shown if shown is not None else next((i for i, s in enumerate(sheets) if s.keep["state"] == "visible"), 0)
    book.names, book.labels = {}, {}
    for name, text in names.items():
        book.names[name.lower()], book.labels[name.lower()] = text, name
    ole = oldfile.names(data) if data[:8] == oldfile.OLE else set()
    if any(n.lower().startswith("_vba_project") for n in ole):
        lost.add("macros")
    if any(n.lower().startswith("_sx_db_cur") for n in ole):
        lost.add("pivot")
    return sorted(lost)


def _rgb(wb, n):
    v = wb.colour_map.get(n)
    return None if v is None else "%02X%02X%02X" % v


def _style(wb, key):
    """The looks, also as openpyxl writes them, so that nothing is lost on the way to .xlsx."""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side

    from .sheetio import _Extra, _hue
    try:
        xf = wb.xf_list[key]
        f = wb.font_list[xf.font_index]
        fmt = wb.format_map[xf.format_key].format_str if xf.format_key in wb.format_map else "General"
    except (IndexError, KeyError):
        return PLAIN
    color = _rgb(wb, f.colour_index)
    back = xf.background
    fill = _rgb(wb, back.pattern_colour_index) if back.fill_pattern else None
    if back.fill_pattern > 1 and fill is None:
        fill = _rgb(wb, back.background_colour_index)
    b, a = xf.border, xf.alignment
    kinds = (None, "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot",
             "dashDotDot", "mediumDashDotDot", "slantDashDot")
    sides = {}
    for name in ("left", "right", "top", "bottom"):
        line = kinds[min(getattr(b, name + "_line_style"), 13)]
        if line:
            sides[name] = Side(style=line, color=_rgb(wb, getattr(b, name + "_colour_index")))
    fmt = fmt or "General"
    general = fmt.lower() in ("general", "")
    style = PLAIN._replace(
        fmt=None if general else fmt, bold=f.weight >= 600 or bool(f.bold), italic=bool(f.italic), underline=bool(f.underline_type),
        align={1: "l", 2: "c", 3: "r", 6: "c"}.get(a.hor_align), color=_hue(color, False) if color else None,
        fill=_hue(fill, True) if fill else None, wrap=bool(a.text_wrapped), border=bool(sides))
    if style == PLAIN and f.height == 200 and f.name in ("Arial", "Calibri", "Arial Cyr"):
        return PLAIN
    under = {1: "single", 2: "double", 0x21: "singleAccounting", 0x22: "doubleAccounting"}.get(f.underline_type)
    parts = (Font(name=f.name or "Arial", size=max(1, min(409, f.height / 20)), bold=style.bold, italic=style.italic, underline=under,
                  strike=bool(f.struck_out) or None, vertAlign={1: "superscript", 2: "subscript"}.get(f.escapement), color=color),
             PatternFill("solid", fgColor=fill) if fill else PatternFill(), Border(**sides),
             Alignment(horizontal={1: "left", 2: "center", 3: "right", 4: "fill", 5: "justify", 6: "centerContinuous", 7: "distributed"}
                       .get(a.hor_align), vertical={0: "top", 1: "center", 3: "justify"}.get(a.vert_align),
                       wrap_text=style.wrap or None, indent=a.indent_level or 0,
                       text_rotation=a.rotation if 0 <= a.rotation <= 180 else 0, shrink_to_fit=bool(a.shrink_to_fit) or None),
             Protection(locked=bool(xf.protection.cell_locked), hidden=bool(xf.protection.formula_hidden)), style)
    return style._replace(extra=_Extra(parts))


# ================================================================ formulas
def _records(d):
    i = 0
    while i + 4 <= len(d):
        op, n = struct.unpack_from("<HH", d, i)
        yield i, op, d[i + 4:i + 4 + n]
        i += 4 + n


def _formulas(d, wb):
    """({number of a sheet: {(row, col): "=formula"}}, {name: "=what it means"}, what is lost)"""
    if wb.biff_version < 50:
        return {}, {}, set()
    dec = Decoder(8 if wb.biff_version >= 80 else 5, wb.encoding or "cp1252")
    starts, tabs, order = {}, [], []            # places of the sheets; names of all tabs, charts too
    books, xti, raw_names, externs = [], [], [], {}
    for _pos, op, x in _records(d):             # the first part: the workbook itself
        if op == 0x0A:
            break
        if op == 0x85 and len(x) > 7:
            place, _hidden, kind = struct.unpack_from("<IBB", x, 0)
            name = unicode_string(x, 7, x[6])[0] if dec.kind == 8 else x[7:7 + x[6]].decode(dec.codec, "replace")
            tabs.append(name)
            if kind == 0:
                starts[place] = len(order)
                order.append(name)
        elif op == 0x1AE and dec.kind == 8:
            books.append("own" if x[2:4] == b"\x01\x04" else "functions" if x[2:4] == b"\x01\x3a" else "other")
        elif op == 0x23 and books:
            n = len(books) - 1
            externs.setdefault(n, []).append(unicode_string(x, 7, x[6])[0] if len(x) > 7 else "")
        elif op == 0x17 and dec.kind == 8:
            count = struct.unpack_from("<H", x, 0)[0]
            xti += [struct.unpack_from("<Hhh", x, 2 + 6 * i) for i in range(min(count, (len(x) - 2) // 6))]
        elif op == 0x18:
            flags, _key, size, cce, _res, tab = struct.unpack_from("<HBBHHH", x, 0)
            if dec.kind == 8:
                name, p = unicode_string(x, 14, size)
            else:
                name, p = x[14:14 + size].decode(dec.codec, "replace"), 14 + size
            if flags & 0x20 and name:
                name = "_xlnm." + BUILT_IN.get(ord(name[0]), "Name")
            raw_names.append((name, flags, x[p:p + cce], x[p + cce:], tab))
    dec.sheets = tabs
    dec.names = [n[0] for n in raw_names]
    for i, (n, first, last) in enumerate(xti):
        kind = books[n] if n < len(books) else "other"
        if kind == "own":
            ok = 0 <= first < len(tabs) and 0 <= last < len(tabs)
            dec.places.append((tabs[first], tabs[last]) if ok else (None, None))
        else:
            dec.places.append(("", ""))
        for k, name in enumerate(externs.get(n, ())):
            if name:
                dec.externals[i, k + 1] = name
    names = {}
    for name, flags, tokens, extra, tab in raw_names:
        if tokens and not flags & 0x0E and not name.startswith("_xlnm") and re.match(r"[^\W\d][\w.?\\]*$|\\\w+$", name):
            try:
                names.setdefault(name, dec.text(tokens, extra))
            except (Unreadable, IndexError, struct.error):
                pass
    out, lost = {}, set()
    now, last, shared, waiting, depth = None, None, {}, [], 0

    def finish():
        cells = out.get(now)
        for cell, anchor in waiting:
            got = shared.get(anchor) or next((s for s in shared.values() if s[0] <= cell[0] <= s[2] and s[1] <= cell[1] <= s[3]), None)
            if got is None or got[6] and (got[0], got[1]) != (got[2], got[3]):      # an array over several cells
                if got is not None:
                    lost.add("arrays")
                continue
            try:
                cells[cell] = dec.text(got[4], got[5], cell, not got[6])
            except (Unreadable, IndexError, struct.error):
                lost.add("formulas")

    for pos, op, x in _records(d):
        if op in (0x809, 0x409, 0x209, 0x09):
            depth += 1
            if depth == 1:
                now, last, shared, waiting = starts.get(pos), None, {}, []
                if now is not None:
                    out[now] = {}
        elif op == 0x0A:
            if depth == 1 and now is not None:
                finish()
                now = None
            depth = max(0, depth - 1)
        elif depth == 2 and op == 0x1001:
            lost.add("charts")                  # units of a chart: it is a chart, not a drawing
        elif now is None or depth != 1:
            continue
        elif op in (0x06, 0x206, 0x406) and len(x) > 22:
            r, c = struct.unpack_from("<HH", x, 0)
            cce = struct.unpack_from("<H", x, 20)[0]
            tokens, last = x[22:22 + cce], (r, c)
            if tokens[:1] == b"\x01" and len(tokens) >= 4:
                waiting.append(((r, c), struct.unpack_from("<HH" if dec.kind == 8 else "<HB", tokens, 1)))
                continue
            try:
                out[now][r, c] = dec.text(tokens, x[22 + cce:], (r, c))
            except (Unreadable, IndexError, struct.error):
                lost.add("formulas")
        elif op in (0x4BC, 0xBC) and last:
            r1, r2, c1, c2 = struct.unpack_from("<HHBB", x, 0)
            cce = struct.unpack_from("<H", x, 8)[0]
            shared[last] = r1, c1, r2, c2, x[10:10 + cce], x[10 + cce:], False
        elif op in (0x221, 0x21) and last:
            r1, r2, c1, c2 = struct.unpack_from("<HHBB", x, 0)
            cce = struct.unpack_from("<H", x, 12)[0]
            shared[last] = r1, c1, r2, c2, x[14:14 + cce], x[14 + cce:], True
        elif op == 0x5D:
            if len(x) > 6 and struct.unpack_from("<H", x, 4)[0] == 8:
                lost.add("pictures")
        elif op == 0x1B0:
            lost.add("conditional")
        elif op == 0x1BE:
            lost.add("validation")
    return out, names, lost
