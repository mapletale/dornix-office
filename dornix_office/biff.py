"""Formulas of binary Excel files (.xls, .xlsb) as text. In them a formula is a row of tokens in
Polish notation, see "Ptg" in [MS-XLS] and [MS-XLSB]."""

import struct

from .formula import MAX_COLS, MAX_ROWS, cell_name, col_name, quote_sheet

_BINARY = {3: "+", 4: "-", 5: "*", 6: "/", 7: "^", 8: "&", 9: "<", 10: "<=", 11: "=", 12: ">=", 13: ">", 14: "<>",
           15: " ", 16: ",", 17: ":"}
ERROR_CODES = {0: "#NULL!", 7: "#DIV/0!", 15: "#VALUE!", 23: "#REF!", 29: "#NAME?", 36: "#NUM!", 42: "#N/A"}
BUILT_IN = {0: "Consolidate_Area", 1: "Auto_Open", 2: "Auto_Close", 3: "Extract", 4: "Database", 5: "Criteria", 6: "Print_Area",
            7: "Print_Titles", 8: "Recorder", 9: "Data_Form", 10: "Auto_Activate", 11: "Auto_Deactivate", 12: "Sheet_Title",
            13: "_FilterDatabase"}
# functions that came with Excel 2007: (name, count of arguments or None)
_NEW = {380: ("CUBEVALUE", None), 381: ("CUBEMEMBER", None), 382: ("CUBEMEMBERPROPERTY", 3), 383: ("CUBERANKEDMEMBER", None),
        384: ("HEX2BIN", None), 385: ("HEX2DEC", 1), 386: ("HEX2OCT", None), 387: ("DEC2BIN", None), 388: ("DEC2HEX", None),
        389: ("DEC2OCT", None), 390: ("OCT2BIN", None), 391: ("OCT2HEX", None), 392: ("OCT2DEC", 1), 393: ("BIN2DEC", 1),
        394: ("BIN2OCT", None), 395: ("BIN2HEX", None), 396: ("IMSUB", 2), 397: ("IMDIV", 2), 398: ("IMPOWER", 2),
        399: ("IMABS", 1), 400: ("IMSQRT", 1), 401: ("IMLN", 1), 402: ("IMLOG2", 1), 403: ("IMLOG10", 1), 404: ("IMSIN", 1),
        405: ("IMCOS", 1), 406: ("IMEXP", 1), 407: ("IMARGUMENT", 1), 408: ("IMCONJUGATE", 1), 409: ("IMAGINARY", 1),
        410: ("IMREAL", 1), 411: ("COMPLEX", None), 412: ("IMSUM", None), 413: ("IMPRODUCT", None), 414: ("SERIESSUM", 4),
        415: ("FACTDOUBLE", 1), 416: ("SQRTPI", 1), 417: ("QUOTIENT", 2), 418: ("DELTA", None), 419: ("GESTEP", None),
        420: ("ISEVEN", 1), 421: ("ISODD", 1), 422: ("MROUND", 2), 423: ("ERF", None), 424: ("ERFC", 1), 425: ("BESSELJ", 2),
        426: ("BESSELK", 2), 427: ("BESSELY", 2), 428: ("BESSELI", 2), 429: ("XIRR", None), 430: ("XNPV", 3),
        431: ("PRICEMAT", None), 432: ("YIELDMAT", None), 433: ("INTRATE", None), 434: ("RECEIVED", None), 435: ("DISC", None),
        436: ("PRICEDISC", None), 437: ("YIELDDISC", None), 438: ("TBILLEQ", 3), 439: ("TBILLPRICE", 3), 440: ("TBILLYIELD", 3),
        441: ("PRICE", None), 442: ("YIELD", None), 443: ("DOLLARDE", 2), 444: ("DOLLARFR", 2), 445: ("NOMINAL", 2),
        446: ("EFFECT", 2), 447: ("CUMPRINC", 6), 448: ("CUMIPMT", 6), 449: ("EDATE", 2), 450: ("EOMONTH", 2),
        451: ("YEARFRAC", None), 452: ("COUPDAYBS", None), 453: ("COUPDAYS", None), 454: ("COUPDAYSNC", None),
        455: ("COUPNCD", None), 456: ("COUPNUM", None), 457: ("COUPPCD", None), 458: ("DURATION", None), 459: ("MDURATION", None),
        460: ("ODDLPRICE", None), 461: ("ODDLYIELD", None), 462: ("ODDFPRICE", None), 463: ("ODDFYIELD", None),
        464: ("RANDBETWEEN", 2), 465: ("WEEKNUM", None), 466: ("AMORDEGRC", None), 467: ("AMORLINC", None), 468: ("CONVERT", 3),
        469: ("ACCRINT", None), 470: ("ACCRINTM", None), 471: ("WORKDAY", None), 472: ("NETWORKDAYS", None), 473: ("GCD", None),
        474: ("MULTINOMIAL", None), 475: ("LCM", None), 476: ("FVSCHEDULE", 2), 477: ("CUBEKPIMEMBER", None),
        478: ("CUBESET", None), 479: ("CUBESETCOUNT", 1), 480: ("IFERROR", 2), 481: ("COUNTIFS", None), 482: ("SUMIFS", None),
        483: ("AVERAGEIF", None), 484: ("AVERAGEIFS", None)}


class Unreadable(ValueError):
    """There is something in the formula that cannot be written as text."""


def function(n):
    from xlrd.formula import func_defs
    if n in func_defs:
        name, low, high = func_defs[n][:3]
        return name, low if low == high else None
    if n in _NEW:
        return _NEW[n]
    raise Unreadable("function %d" % n)


def unicode_string(data, pos, count):
    """(text, position after it) of characters with a byte of flags before them (Excel 97)."""
    flags = data[pos]
    pos += 1
    if flags & 1:
        return data[pos:pos + 2 * count].decode("utf-16-le", "replace"), pos + 2 * count
    return data[pos:pos + count].decode("latin-1"), pos + count


class Decoder:
    """kind: 5 (Excel 5 and 95), 8 (Excel 97-2003) or 12 (xlsb)."""

    def __init__(self, kind, codec="cp1252"):
        self.kind, self.codec = kind, codec
        self.names = []             # defined names in their order
        self.sheets = []            # names of the sheets
        self.places = []            # for a reference to another sheet: (first name, last name), "" for another file
        self.externals = {}         # (number of the place, number of the name): text
        self.tables = {}            # number of a table: (sheet name, r1, c1, r2, c2, has a header, has totals)

    # ---------------------------------------------------------------- references
    def _cell(self, d, i):
        """(row, col, row is relative, col is relative, size)"""
        if self.kind == 5:
            r, c = struct.unpack_from("<HB", d, i)
            return r & 0x3FFF, c, bool(r & 0x8000), bool(r & 0x4000), 3
        r, c = struct.unpack_from("<HH" if self.kind == 8 else "<IH", d, i)
        return r, c & 0x3FFF, bool(c & 0x8000), bool(c & 0x4000), 4 if self.kind == 8 else 6

    def _area(self, d, i):
        if self.kind == 5:
            r1, r2, c1, c2 = struct.unpack_from("<HHBB", d, i)
            return ((r1 & 0x3FFF, c1, bool(r1 & 0x8000), bool(r1 & 0x4000)),
                    (r2 & 0x3FFF, c2, bool(r2 & 0x8000), bool(r2 & 0x4000)), 6)
        r1, r2, c1, c2 = struct.unpack_from("<HHHH" if self.kind == 8 else "<IIHH", d, i)
        return ((r1, c1 & 0x3FFF, bool(c1 & 0x8000), bool(c1 & 0x4000)),
                (r2, c2 & 0x3FFF, bool(c2 & 0x8000), bool(c2 & 0x4000)), 8 if self.kind == 8 else 12)

    def _move(self, p, home, near):
        """In shared formulas relative references are distances from the cell."""
        r, c, rr, cr = p
        rows, cols = (MAX_ROWS, MAX_COLS) if self.kind == 12 else (16384 if self.kind == 5 else 65536, 256)
        if near:
            r = (home[0] + r) % rows if rr else r
            c = (home[1] + c) % cols if cr else c
        return r, c, rr, cr

    @staticmethod
    def _show(p):
        r, c, rr, cr = p
        return "%s%s%s%d" % ("" if cr else "$", col_name(c), "" if rr else "$", r + 1)

    def _show_area(self, a, b):
        rows, cols = (MAX_ROWS, MAX_COLS) if self.kind == 12 else (16384 if self.kind == 5 else 65536, 256)
        if a[0] == 0 and b[0] == rows - 1:
            return "%s%s:%s%s" % ("" if a[3] else "$", col_name(a[1]), "" if b[3] else "$", col_name(b[1]))
        if a[1] == 0 and b[1] == cols - 1:
            return "%s%d:%s%d" % ("" if a[2] else "$", a[0] + 1, "" if b[2] else "$", b[0] + 1)
        return self._show(a) + ":" + self._show(b)

    def _sheet(self, n):
        if not 0 <= n < len(self.places):
            raise Unreadable("sheet %d" % n)
        first, last = self.places[n]
        return self._prefix(first, last)

    @staticmethod
    def _prefix(first, last):
        if first is None:
            return "#REF!"
        if first == "":
            return "[1]Sheet!"          # another file
        if first == last:
            return quote_sheet(first) + "!"
        return "'%s:%s'!" % (first.replace("'", "''"), last.replace("'", "''"))

    def _old_place(self, d, i):
        """Excel 5: the sheet is written in the reference itself."""
        n, first, last = struct.unpack_from("<h8xhh", d, i)
        if n >= 0:
            return "[1]Sheet!"
        if not (0 <= first < len(self.sheets) and 0 <= last < len(self.sheets)):
            return "#REF!"
        return self._prefix(self.sheets[first], self.sheets[last])

    # ---------------------------------------------------------------- tokens
    def text(self, d, extra=b"", home=(0, 0), near=False):
        """The formula with its "=". near: the references are distances from home."""
        out, i, k = [], 0, self.kind
        ex = 0
        while i < len(d):
            t = d[i]
            i += 1
            base = t if t < 0x20 else t & 0x1F | 0x20
            if base in _BINARY:
                b, a = out.pop(), out.pop()
                out.append(a + _BINARY[base] + b)
            elif base == 0x12:
                out.append("+" + out.pop())
            elif base == 0x13:
                out.append("-" + out.pop())
            elif base == 0x14:
                out.append(out.pop() + "%")
            elif base == 0x15:
                out.append("(" + out.pop() + ")")
            elif base == 0x16:
                out.append("")
            elif base == 0x17:
                if k == 12:
                    n = struct.unpack_from("<H", d, i)[0]
                    s, i = d[i + 2:i + 2 + 2 * n].decode("utf-16-le", "replace"), i + 2 + 2 * n
                elif k == 8:
                    s, i = unicode_string(d, i + 1, d[i])
                else:
                    s, i = d[i + 1:i + 1 + d[i]].decode(self.codec, "replace"), i + 1 + d[i]
                out.append('"' + s.replace('"', '""') + '"')
            elif base == 0x18 and k == 12:          # a part of a table
                if d[i] != 0x19:
                    raise Unreadable("list")
                place, flags, number, c1, c2 = struct.unpack_from("<HHIHH", d, i + 1)
                i += 13
                out.append(self._table(number, flags, c1, c2, home))
            elif base == 0x19:
                flags, n = struct.unpack_from("<BH", d, i)
                i += 3
                if flags & 4:
                    i += 2 * (n + 1)
                if flags & 0x10:
                    out.append("SUM(" + out.pop() + ")")
            elif base == 0x1C:
                out.append(ERROR_CODES.get(d[i], "#N/A"))
                i += 1
            elif base == 0x1D:
                out.append("TRUE" if d[i] else "FALSE")
                i += 1
            elif base == 0x1E:
                out.append(str(struct.unpack_from("<H", d, i)[0]))
                i += 2
            elif base == 0x1F:
                out.append(_number(struct.unpack_from("<d", d, i)[0]))
                i += 8
            elif base == 0x20:
                s, ex = self._array(extra, ex)
                out.append(s)
                i += 14 if k == 12 else 7
            elif base in (0x21, 0x22):
                if base == 0x21:
                    code = struct.unpack_from("<H", d, i)[0]
                    i += 2
                    name, n = function(code)
                    if n is None:
                        raise Unreadable(name)
                else:
                    n, code = struct.unpack_from("<BH", d, i)
                    i += 3
                    n, code = n & 0x7F, code & 0x7FFF
                    name = None if code == 255 else function(code)[0]
                args = out[len(out) - n:] if n else []
                del out[len(out) - n:]
                if name is None:
                    if not args:
                        raise Unreadable("function without a name")
                    name = args.pop(0).rpartition("!")[2]
                    if name.lower().startswith(("_xlfn.", "_xlws.")):
                        name = name[6:]
                # (A1,B2) as one argument needs its brackets, which are a token of their own
                out.append("%s(%s)" % (name, ",".join(args)))
            elif base == 0x23:
                n = struct.unpack_from("<H" if k != 12 else "<I", d, i)[0]
                i += {5: 14, 8: 4, 12: 4}[k]
                if not 1 <= n <= len(self.names):
                    raise Unreadable("name %d" % n)
                out.append(self.names[n - 1])
            elif base in (0x24, 0x2C):
                p = self._cell(d, i)
                i += p[4]
                p = p[:4]
                if base == 0x2C:
                    p = self._signed(p)
                out.append(self._show(self._move(p, home, base == 0x2C)))
            elif base in (0x25, 0x2D):
                a, b, size = self._area(d, i)
                i += size
                if base == 0x2D:
                    a, b = self._signed(a), self._signed(b)
                out.append(self._show_area(self._move(a, home, base == 0x2D), self._move(b, home, base == 0x2D)))
            elif base in (0x26, 0x27, 0x28):
                i += 6
                if base == 0x26 and k != 5:             # a list of areas lies after the formula
                    n = int.from_bytes(extra[ex:ex + (4 if k == 12 else 2)], "little")
                    ex += 4 + 16 * n if k == 12 else 2 + 8 * n
            elif base in (0x29, 0x2E, 0x2F):
                i += 2
            elif base == 0x2A:
                out.append("#REF!")
                i += {5: 3, 8: 4, 12: 6}[k]
            elif base == 0x2B:
                out.append("#REF!")
                i += {5: 6, 8: 8, 12: 12}[k]
            elif base == 0x39:
                if k == 5:
                    n, name = struct.unpack_from("<h8xH", d, i)
                    i += 24
                    n = -n if n < 0 else n
                else:
                    n, name = struct.unpack_from("<HH" if k == 8 else "<HI", d, i)
                    i += 6
                got = self.externals.get((n, name))
                if got is None and 0 <= n < len(self.places) and self.places[n][0] and 1 <= name <= len(self.names):
                    got = self.names[name - 1]
                if got is None:
                    raise Unreadable("name of another file")
                out.append(got)
            elif base in (0x3A, 0x3B, 0x3C, 0x3D):
                if k == 5:
                    head = self._old_place(d, i)
                    i += 14
                else:
                    n = struct.unpack_from("<H", d, i)[0]
                    head = self._sheet(n) if base < 0x3C else "#REF!"
                    i += 2
                if base in (0x3A, 0x3C):
                    p = self._cell(d, i)
                    i += p[4]
                    ref = self._show(self._move(self._signed(p[:4]) if near else p[:4], home, near))
                else:
                    a, b, size = self._area(d, i)
                    i += size
                    if near:
                        a, b = self._signed(a), self._signed(b)
                    ref = self._show_area(self._move(a, home, near), self._move(b, home, near))
                out.append("#REF!" if base >= 0x3C or head == "#REF!" else head + ref)
            else:
                raise Unreadable("token %02X" % t)
        if len(out) != 1:
            raise Unreadable("%d parts" % len(out))
        return "=" + out[0]

    def _signed(self, p):
        """Columns of Excel 97 take one byte of a distance."""
        r, c, rr, cr = p
        return r, c & 0xFF if self.kind != 12 else c, rr, cr

    def _table(self, number, flags, c1, c2, home):
        t = self.tables.get(number)
        if t is None:
            raise Unreadable("table %d" % number)
        sheet, r1, left, r2, right, header, totals = t
        kind = flags & 3
        first, last = (left, right) if kind == 0 else (left + c1, left + (c2 if kind == 2 else c1))
        rows = flags >> 2 & 0x1F            # 1 all, 2 headers, 4 data, 8 totals, 16 this row
        if rows & 16:
            a = b = home[0]
        elif rows & 1:
            a, b = r1, r2
        else:
            a = r1 if rows & 2 else r2 if rows == 8 else r1 + header
            b = r1 if rows == 2 else r2 if rows & 8 else r2 - totals
        ref = "%s:%s" % (cell_name(a, first), cell_name(b, last)) if (a, first) != (b, last) else cell_name(a, first)
        return quote_sheet(sheet) + "!" + ref

    def _array(self, d, i):
        """A table of values: {1,2;3,4}"""
        if self.kind == 12:
            cols, rows = struct.unpack_from("<II", d, i)        # it is written so: columns first
            i += 8
        elif len(d) >= i + 3:
            cols, rows = d[i] + 1 if self.kind == 8 else d[i] or 256, struct.unpack_from("<H", d, i + 1)[0] + (self.kind == 8)
            i += 3
        else:
            raise Unreadable("array")
        if rows * cols > 100000:
            raise Unreadable("array")
        out = []
        for _r in range(rows):
            line = []
            for _c in range(cols):
                t = d[i]
                i += 1
                if self.kind == 12:
                    if t == 0:
                        line.append(_number(struct.unpack_from("<d", d, i)[0]))
                        i += 8
                    elif t == 1:
                        n = struct.unpack_from("<H", d, i)[0]
                        line.append('"%s"' % d[i + 2:i + 2 + 2 * n].decode("utf-16-le", "replace").replace('"', '""'))
                        i += 2 + 2 * n
                    elif t == 2:
                        line.append("TRUE" if d[i] else "FALSE")
                        i += 1
                    elif t == 4:
                        line.append(ERROR_CODES.get(d[i], "#N/A"))
                        i += 4
                    else:
                        raise Unreadable("array")
                elif t == 1:
                    line.append(_number(struct.unpack_from("<d", d, i)[0]))
                    i += 8
                elif t == 2:
                    if self.kind == 8:
                        s, i = unicode_string(d, i + 2, struct.unpack_from("<H", d, i)[0])
                    else:
                        s, i = d[i + 1:i + 1 + d[i]].decode(self.codec, "replace"), i + 1 + d[i]
                    line.append('"%s"' % s.replace('"', '""'))
                else:
                    line.append({0: '""', 4: "TRUE" if d[i] else "FALSE", 16: ERROR_CODES.get(d[i], "#N/A")}.get(t, '""'))
                    i += 8
            out.append(",".join(line))
        return "{%s}" % ";".join(out), i


def _number(v):
    if v == int(v) and abs(v) < 1e15:
        return str(int(v))
    return repr(v).upper().replace("E+0", "E+").replace("E-0", "E-")
