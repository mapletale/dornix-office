"""Binary workbooks of Excel 2007 and later (.xlsb)."""

import posixpath
import re
import struct

from ded.i18n import _

from .base import FormatError
from .biff import BUILT_IN, ERROR_CODES, Decoder, Unreadable
from .formula import ERRORS, VALUE
from .markup import read_xml
from .sheet import PLAIN, Cell, Sheet


def _records(d):
    i, n = 0, len(d)
    while i < n:
        op = d[i]
        i += 1
        if op & 0x80 and i < n:
            op = op & 0x7F | (d[i] & 0x7F) << 7
            i += 1
        size = shift = 0
        while i < n:
            b = d[i]
            i += 1
            size |= (b & 0x7F) << shift
            shift += 7
            if not b & 0x80 or shift > 21:
                break
        yield op, d[i:i + size]
        i += size


def _string(d, i):
    n = struct.unpack_from("<I", d, i)[0]
    if n == 0xFFFFFFFF:
        return "", i + 4
    return d[i + 4:i + 4 + 2 * n].decode("utf-16-le", "replace"), i + 4 + 2 * n


def _tokens(d, i):
    """(tokens, what follows them)"""
    n = struct.unpack_from("<I", d, i)[0]
    k = i + 4 + n
    more = struct.unpack_from("<I", d, k)[0] if k + 4 <= len(d) else 0
    return d[i + 4:k], d[k + 4:k + 4 + more]


def _rk(v):
    x = v >> 2 if not v & 0x80000000 else (v >> 2) - (1 << 30)
    if not v & 2:
        x = struct.unpack("<d", struct.pack("<Q", (v & 0xFFFFFFFC) << 32))[0]
    return x / 100 if v & 1 else x


def _plain(v):
    return int(v) if isinstance(v, float) and v == v and abs(v) < 1e15 and v == int(v) else v


def _part(z, name):
    """A part by its name; case is not kept by every program."""
    try:
        return z.read(name)
    except KeyError:
        low = name.lower()
        found = next((n for n in z.namelist() if n.lower() == low), None)
        return z.read(found) if found else b""


def _relations(z, part):
    folder, name = posixpath.split(part)
    try:
        root = read_xml(z, "%s/_rels/%s.rels" % (folder, name))
    except FormatError:
        root = None
    return {r.get("Id"): (posixpath.normpath(posixpath.join(folder, r.get("Target", ""))).lstrip("/"), r.get("Type", ""))
            for r in (root if root is not None else ()) if r.get("TargetMode") != "External"}


class _Looks:
    def __init__(self, data):
        self.fonts, self.fills, self.borders, self.formats, self.xfs = [], [], [], {}, []
        self.done = {}
        inside = False
        for op, d in _records(data):
            if op == 44:
                self.formats[struct.unpack_from("<H", d, 0)[0]] = _string(d, 2)[0]
            elif op == 43:
                size, flags, weight, script = struct.unpack_from("<HHHH", d, 0)
                self.fonts.append((size / 20, bool(flags & 2), bool(flags & 8), weight >= 600, script, d[8], d[12:20], _string(d, 21)[0]))
            elif op == 45:
                self.fills.append((struct.unpack_from("<I", d, 0)[0], d[4:12]))
            elif op == 46:
                self.borders.append([(d[1 + 10 * i], d[3 + 10 * i:11 + 10 * i]) for i in range(4)])
            elif op in (617, 618):
                inside = op == 617
            elif op == 47 and inside:
                self.xfs.append(struct.unpack_from("<HHHHHBBH", d, 0))

    def _color(self, c, fill, openpyxl=False):
        """A color of the program, or an openpyxl one."""
        from openpyxl.styles import Color

        from .sheetio import _hue, _theme_hue
        if len(c) < 8 or not c[0] >> 1:
            return None
        kind, index, tint = c[0] >> 1, c[1], struct.unpack_from("<h", c, 2)[0] / 32767
        color = Color(theme=index, tint=tint) if kind == 3 else Color(indexed=index) if kind == 1 and index < 64 else \
            Color(rgb="FF%02X%02X%02X" % tuple(c[4:7])) if kind == 2 else None
        if openpyxl or color is None:
            return color
        return _theme_hue(color, not fill) if kind == 3 else _hue("%02X%02X%02X" % tuple(c[4:7]), fill)

    def style(self, n):
        got = self.done.get(n)
        if got is None:
            got = self.done[n] = self._make(n) if n < len(self.xfs) else PLAIN
        return got

    def _make(self, n):
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
        from openpyxl.styles.numbers import BUILTIN_FORMATS

        from .sheetio import _Extra
        _up, fmt, font, fill, border, turn, indent, flags = self.xfs[n]
        fmt = self.formats.get(fmt) or BUILTIN_FORMATS.get(fmt, "General")
        size, italic, strike, bold, script, under, color, name = self.fonts[font] if font < len(self.fonts) else \
            (11, False, False, False, 0, 0, b"", "Calibri")
        pattern, back = self.fills[fill] if fill < len(self.fills) else (0, b"")
        lines = self.borders[border] if border < len(self.borders) else []
        kinds = (None, "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot",
                 "dashDotDot", "mediumDashDotDot", "slantDashDot")
        sides = {side: Side(style=kinds[min(k, 13)], color=self._color(c, False, True))
                 for side, (k, c) in zip(("top", "bottom", "left", "right"), lines) if k}
        side = flags & 7
        style = PLAIN._replace(fmt=None if fmt == "General" else fmt, bold=bold, italic=italic, underline=bool(under),
                               align={1: "l", 2: "c", 3: "r", 6: "c"}.get(side), color=self._color(color, False),
                               fill=self._color(back, True) if pattern == 1 else None, wrap=bool(flags & 0x40), border=bool(sides))
        if style == PLAIN and name in ("Calibri", "Arial") and size in (10, 11):
            return PLAIN
        parts = (Font(name=name or "Calibri", size=max(1, min(409, size)), bold=bold, italic=italic, strike=strike or None,
                      underline={1: "single", 2: "double", 33: "singleAccounting", 34: "doubleAccounting"}.get(under),
                      vertAlign={1: "superscript", 2: "subscript"}.get(script), color=self._color(color, False, True)),
                 PatternFill("solid", fgColor=self._color(back, True, True)) if pattern == 1 and self._color(back, True, True) else PatternFill(),
                 Border(**sides),
                 Alignment(horizontal={1: "left", 2: "center", 3: "right", 4: "fill", 5: "justify", 6: "centerContinuous", 7: "distributed"}
                           .get(side), vertical={0: "top", 1: "center", 3: "justify"}.get(flags >> 3 & 7), wrap_text=style.wrap or None,
                           indent=indent, text_rotation=turn if turn <= 180 else 0),
                 Protection(locked=bool(flags >> 8 & 1) if flags >> 8 & 3 else True), style)
        return style._replace(extra=_Extra(parts))


def load(book, z, names):
    """Fill the workbook. Return what is lost."""
    main = next((n for n in names if n.lower() == "xl/workbook.bin"), None)
    if main is None:
        raise FormatError(_("The file is damaged or is not a workbook"))
    rels = _relations(z, main)
    dec = Decoder(12)
    tabs, raw_names, books, xti, old_days = [], [], [], [], False
    for op, d in _records(_part(z, main)):
        if op == 156:
            state = struct.unpack_from("<I", d, 0)[0]
            rid, i = _string(d, 8)
            tabs.append((_string(d, i)[0], rels.get(rid, ("", ""))[0], state))
        elif op == 153 and d:
            old_days = bool(d[0] & 1)
        elif op == 39:
            flags = struct.unpack_from("<I", d, 0)[0]
            name, i = _string(d, 9)
            raw_names.append((name, flags) + _tokens(d, i))
        elif op in (355, 357, 358, 667):
            books.append(op in (357, 358))
        elif op == 362:
            n = struct.unpack_from("<I", d, 0)[0]
            xti = [struct.unpack_from("<Iii", d, 4 + 12 * i) for i in range(min(n, (len(d) - 4) // 12))]
    titles = [t[0] for t in tabs]
    for n, first, last in xti:
        if n < len(books) and books[n]:
            ok = 0 <= first < len(titles) and 0 <= last < len(titles)
            dec.places.append((titles[first], titles[last]) if ok else (None, None))
        else:
            dec.places.append(("", ""))
    dec.sheets = titles
    dec.names = ["_xlnm." + BUILT_IN.get(ord(n[0]), "Name") if f & 0x20 and len(n) == 1 else n for n, f, _t, _e in raw_names]
    lost = set()
    for title, part, _state in tabs:
        for target, kind in _relations(z, part).values():
            if kind.endswith("/table"):
                for op, d in _records(_part(z, target)):
                    if op == 343:
                        r1, r2, c1, c2, _lt, number, head, total = struct.unpack_from("<8I", d, 0)
                        dec.tables[number] = title, r1, c1, r2, c2, head, total
                        break
                lost.add("tables")
            elif kind.endswith("/comments"):
                lost.add("comments")
    strings = []
    for op, d in _records(_part(z, "xl/sharedStrings.bin")):
        if op == 19:
            strings.append(_string(d, 1)[0])
    looks = _Looks(_part(z, "xl/styles.bin"))
    sheets = []
    for title, part, state in tabs:
        if "/chartsheets/" in "/" + part or "/dialogsheets/" in "/" + part:
            lost.add("charts")
            continue
        s = Sheet(title)
        s.keep = {"state": ("visible", "hidden", "veryHidden")[min(2, state)]}
        sheets.append(s)
        _sheet(s, _part(z, part), dec, strings, looks, old_days, lost)
    if not sheets:
        raise FormatError(_("There are no sheets with cells in this file"))
    book.sheets = tuple(sheets)
    book.active = next((i for i, s in enumerate(sheets) if s.keep["state"] == "visible"), 0)
    book.names, book.labels = {}, {}
    for (name, flags, tokens, extra) in raw_names:
        if tokens and not flags & 0x3F and re.match(r"[^\W\d][\w.?\\]*$|\\\w+$", name) and name.lower() not in book.names:
            try:
                book.names[name.lower()] = dec.text(tokens, extra)
                book.labels[name.lower()] = name
            except (Unreadable, IndexError, struct.error):
                pass
    low = [n.lower() for n in names]
    for start, key in (("xl/vbaproject.bin", "macros"), ("xl/pivottables/", "pivot"), ("xl/media/", "pictures"), ("xl/charts/", "charts")):
        if any(n.startswith(start) for n in low):
            lost.add(key)
    return sorted(lost)


def _sheet(s, data, dec, strings, looks, old_days, lost):
    r, last, shared, waiting = 0, None, {}, []
    for op, d in _records(data):
        if 1 <= op <= 11 or op == 62:
            c, xf = struct.unpack_from("<II", d, 0)
            style = looks.style(xf & 0xFFFFFF)
            f = None
            i = 8
            if op == 1:
                if style != PLAIN:
                    s.cells[r, c] = Cell(None, style)
                continue
            if op == 2:
                v = _plain(_rk(struct.unpack_from("<I", d, 8)[0]))
            elif op in (3, 11):
                v, i = ERRORS.get(ERROR_CODES.get(d[8]), VALUE), 9
            elif op in (4, 10):
                v, i = bool(d[8]), 9
            elif op in (5, 9):
                v, i = _plain(struct.unpack_from("<d", d, 8)[0]), 16
            elif op in (6, 8):
                v, i = _string(d, 8)
            elif op == 62:
                v = _string(d, 9)[0]
            else:
                n = struct.unpack_from("<I", d, 8)[0]
                v = strings[n] if n < len(strings) else ""
            if old_days and op in (2, 5) and type(v) in (int, float) and re.search("[dy]", re.sub(r'"[^"]*"|\\.|\[[^\]]*\]', "", style.fmt or "")):
                v += 1462
            if 8 <= op <= 11:
                last = r, c
                tokens, extra = _tokens(d, i + 2)
                if tokens[:1] == b"\x01":
                    waiting.append(((r, c), (struct.unpack_from("<I", tokens, 1)[0], struct.unpack_from("<I", extra, 0)[0] if len(extra) >= 4 else c)))
                else:
                    try:
                        f = dec.text(tokens, extra, (r, c))
                    except (Unreadable, IndexError, struct.error):
                        lost.add("formulas")
            if f is not None:
                s.known[r, c] = f, v
            s.cells[r, c] = Cell(f, style) if f is not None else Cell(v, style, isinstance(v, str) and v.startswith("="))
        elif op == 0:
            r = struct.unpack_from("<I", d, 0)[0]
            if len(d) > 11 and d[11] & 0x10:
                s.hidden_rows |= {r}
        elif op in (426, 427) and last:
            r1, r2, c1, c2 = struct.unpack_from("<4I", d, 0)
            tokens, extra = _tokens(d, 17 if op == 426 else 16)
            shared[last] = r1, c1, r2, c2, tokens, extra, op == 426
        elif op == 60:
            first, end, width, _xf, flags = struct.unpack_from("<4IH", d, 0)
            for c in range(first, min(end + 1, first + 500)):
                if flags & 1:
                    s.hidden_cols |= {c}
                else:
                    s.widths[c] = max(1, min(int(round(width / 256)), 200))
        elif op == 176:
            r1, r2, c1, c2 = struct.unpack_from("<4I", d, 0)
            s.merges += ((r1, c1, r2, c2),)
        elif op == 151 and len(d) >= 29 and d[28] & 1:
            x, y = struct.unpack_from("<dd", d, 0)
            s.freeze = int(y), int(x)
        elif op in (461, 1045):
            lost.add("conditional")
        elif op == 573:
            lost.add("validation")
    for cell, anchor in waiting:
        got = shared.get(anchor) or next((g for g in shared.values() if g[0] <= cell[0] <= g[2] and g[1] <= cell[1] <= g[3]), None)
        if got is None or got[6] and (got[0], got[1]) != (got[2], got[3]):
            if got is not None:
                lost.add("arrays")
            continue
        try:
            f = dec.text(got[4], got[5], cell, not got[6])
        except (Unreadable, IndexError, struct.error):
            lost.add("formulas")
            continue
        old = s.cells[cell]
        s.known[cell] = f, old.v
        s.cells[cell] = Cell(f, old.style)
