"""Reading of old Word files (.doc, .dot): Word 97-2007 and Word 6 / 95.

The text of such a file is a chain of pieces; its looks are lists of small commands ("sprm") kept
apart from the text, by positions in the file. See [MS-DOC]. The result is the blocks of markup.py.
"""

import bisect
import re
import struct

from ded.i18n import _

from . import oldfile
from .base import FormatError
from .oldfile import u8, u16, u32

# sizes of the commands of Word 6, which have one byte of a code; -1: the size is in the next byte
_OLD = {2: 2, 3: -1, 12: -1, 15: -1, 16: 2, 17: 2, 18: 2, 19: 2, 20: 4, 21: 2, 22: 2, 23: -1, 26: 2, 27: 2, 28: 2,
        36: 2, 45: 2, 46: 2, 47: 2, 48: 2, 49: 2, 68: -1, 69: 2, 70: 4, 72: 2, 73: 3, 74: -1, 80: 2, 81: -1, 82: -1,
        83: 0, 93: 2, 95: 3, 96: 2, 97: 2, 99: 2, 103: -1, 105: -1, 106: -1, 107: 2, 108: -1, 109: 2, 110: 2}
_OLD.update({n: 2 for n in list(range(30, 36)) + list(range(38, 44))})
_OLD.update({n: 1 for n in (4, 5, 6, 7, 8, 9, 10, 11, 13, 14, 24, 25, 29, 37, 44, 50, 51, 65, 66, 67, 71, 75, 85, 86, 87, 88, 89,
                            90, 91, 92, 94, 98, 100, 101, 102, 104, 117, 118)})
# the same commands under one name
_NAMES = {0x4600: "istd", 0x2416: "table", 0x2417: "row", 0x6649: "depth", 0x244B: "cell", 0x244C: "inrow",
          0x260A: "level", 0x460B: "list", 0x2403: "jc", 0x2461: "jc", 0x2407: "page", 0x2640: "outline",
          0x840F: "left", 0x845E: "left", 0x8411: "first", 0x8460: "first",
          0x0835: "b", 0x0836: "i", 0x0837: "s", 0x2A3E: "u", 0x083C: "hidden", 0x4A30: "style", 0x0855: "special",
          0x4A4F: "font", 0x6A09: "symbol", 0x0800: "deleted", 0x2A33: "plain", 0x0802: "code", 0x6646: "huge"}
_OLD_NAMES = {2: "istd", 24: "table", 25: "row", 5: "jc", 9: "page", 17: "left", 19: "first", 85: "b", 86: "i", 87: "s",
              94: "u", 92: "hidden", 80: "style", 117: "special", 93: "font", 65: "deleted", 83: "plain"}
_TOGGLES = "bis"


def _sprms(data, old):
    """[(name, value)] of a list of commands; unknown ones are passed over."""
    out, i, n = [], 0, len(data)
    while i < n:
        if old:
            code = data[i]
            i += 1
            size = _OLD.get(code)
            if size is None:
                break
            name = _OLD_NAMES.get(code)
            if size < 0:
                size = u8(data, i)
                i += 1
        else:
            if i + 2 > n:
                break
            code = u16(data, i)
            i += 2
            name = _NAMES.get(code)
            size = (1, 1, 2, 4, 2, 2, -1, 3)[code >> 13]
            if size < 0:
                if code == 0xD608:              # borders of a table
                    size = u16(data, i) - 1
                    i += 2
                else:
                    size = u8(data, i)
                    i += 1
                    if code == 0xC615 and size == 255:
                        k = u8(data, i)
                        size = 2 + k * 4 + u8(data, i + 1 + k * 4) * 3
        if name:
            v = data[i:i + size]
            out.append((name, int.from_bytes(v, "little")))
        i += max(0, size)
    return out


class _Style:
    __slots__ = ("sti", "base", "para", "char", "name")

    def __init__(self):
        self.sti, self.base, self.para, self.char, self.name = -1, 0xFFF, [], [], ""


class Reader:
    def __init__(self, data):
        ole = oldfile.streams(data)
        self.ole = ole
        self.main = m = ole.get("worddocument", b"")
        if len(m) < 0x80:
            raise FormatError(_("The file is damaged or is not a document"))
        ident, self.fib = u16(m, 0), u16(m, 2)
        if ident not in (0xA5EC, 0xA5DC, 0xA697, 0xA698, 0xA699) or self.fib < 101:
            raise FormatError(_("This version of Word is too old"))
        flags = u16(m, 0x0A)
        if flags & 0x0100:
            raise FormatError(_("The file is protected by a password of another program"))
        self.old = self.fib < 190
        self.wide = not self.old or bool(flags & 0x1000)        # two bytes for a letter
        self.table = m if self.old else ole.get("1table" if flags & 0x0200 else "0table") or ole.get("1table") or ole.get("0table") or b""
        self.lid = u16(m, 6)
        self.codec = oldfile.codec_of_language(self.lid)
        base = 0x34 if self.old else 0x4C
        self.sizes = [u32(m, base + 4 * i) for i in range(8)]   # text, notes, headers, macros, comments, end notes, boxes
        if self.old:
            spots = {"stsh": 0x60, "fnd": 0x68, "fndtxt": 0x70, "chpx": 0xB8, "papx": 0xC0, "ffn": 0xD0, "clx": 0x160}
        else:
            spots = {k: 0x9A + 8 * i for k, i in (("stsh", 1), ("fnd", 2), ("fndtxt", 3), ("chpx", 12), ("papx", 13),
                                                  ("ffn", 15), ("clx", 33), ("end", 46), ("endtxt", 47), ("lst", 73), ("lfo", 74))}
        self.spots = {k: (u32(m, p), u32(m, p + 4)) for k, p in spots.items() if p + 8 <= len(m)}
        self.fonts = self._fonts()
        self.styles = self._styles()
        self.lists, self.overrides = {}, []
        if not self.old:
            try:
                self._lists()
            except (IndexError, struct.error):
                pass
        self.chars = self._runs("chpx")
        self.paras = self._runs("papx")
        self.lost = set()
        self._cache = {}

    def part(self, name):
        at, size = self.spots.get(name, (0, 0))
        return self.table[at:at + size] if size and at < len(self.table) else b""

    # ---------------------------------------------------------------- tables of the file
    def _fonts(self):
        data = self.part("ffn")
        out, i = [], 2 if self.old else 4
        while i + 6 < len(data):
            n = data[i]
            one = data[i + 1:i + 1 + n]
            if self.old:
                name = one[5:].split(b"\0")[0].decode("cp1252", "replace")
            else:
                name = one[39:].decode("utf-16-le", "replace").split("\0")[0]
            out.append((name, one[3] if len(one) > 3 else 0))
            i += n + 1
        return out

    def _styles(self):
        data = self.part("stsh")
        out = []
        if len(data) < 6:
            return out
        head = u16(data, 0)
        base = u16(data, 4)
        i = 2 + head
        while i + 2 <= len(data) and len(out) < 5000:
            n = u16(data, i)
            std = data[i + 2:i + 2 + n]
            i += 2 + n + (n & 1 if self.old else 0)
            s = _Style()
            out.append(s)
            if len(std) < 8:
                continue
            s.sti = u16(std, 0) & 0xFFF
            kind, s.base = u16(std, 2) & 15, u16(std, 2) >> 4
            count = u16(std, 4) & 15
            if self.old:
                k = u8(std, base)
                s.name = std[base + 1:base + 1 + k].decode("cp1252", "replace")
                p = base + 2 + k
            else:
                k = u16(std, base)
                s.name = std[base + 2:base + 2 + 2 * k].decode("utf-16-le", "replace")
                p = base + 4 + 2 * k
            for j in range(count):
                p += p & 1
                size = u16(std, p)
                body = std[p + 2:p + 2 + size]
                p += 2 + size
                if kind == 1 and j == 0:
                    s.para = _sprms(body[2:], self.old)
                elif kind == 1 and j == 1 or kind == 2 and j == 0:
                    s.char = _sprms(body, self.old)
        return out

    def _lists(self):
        at, size = self.spots.get("lst", (0, 0))
        t = self.table
        if not size:
            return
        n = u16(t, at)
        heads = [(u32(t, at + 2 + 28 * i), t[at + 2 + 28 * i + 26]) for i in range(n)]
        p = at + 2 + 28 * n
        for lsid, flags in heads:
            levels = []
            for _i in range(1 if flags & 1 else 9):
                start, nfc = struct.unpack_from("<iB", t, p)
                cb_ch, cb_pa = t[p + 24], t[p + 25]
                p += 28 + cb_ch + cb_pa
                p += 2 + 2 * u16(t, p)
                levels.append((nfc, start))
            self.lists[lsid] = levels
        at, size = self.spots.get("lfo", (0, 0))
        if size:
            self.overrides = [u32(t, at + 4 + 16 * i) for i in range(min(u32(t, at), size // 16))]

    def _runs(self, name):
        """[(first, last, style, commands)] by positions in the file, sorted."""
        plc = self.part(name)
        size = 2 if self.old else 4
        n = (len(plc) - 4) // (4 + size) if plc else 0
        pages = [int.from_bytes(plc[4 * (n + 1) + size * i:4 * (n + 1) + size * (i + 1)], "little") & 0x3FFFFF for i in range(n)]
        out, m = [], self.main
        width = (1 if name == "chpx" else 7 if self.old else 13)
        for pn in pages:
            page = m[pn * 512:pn * 512 + 512]
            if len(page) < 512:
                continue
            count = page[511]
            if count * (4 + width) + 4 > 511:
                continue
            fcs = struct.unpack_from("<%dI" % (count + 1), page, 0)
            for i in range(count):
                off = page[4 * (count + 1) + width * i] * 2
                istd, body = 0, b""
                if off:
                    cb = page[off]
                    if name == "chpx":
                        body = page[off + 1:off + 1 + cb]
                    else:
                        if self.old:
                            one = page[off + 1:off + 1 + 2 * cb]
                        elif cb:
                            one = page[off + 1:off + 2 * cb]
                        else:
                            one = page[off + 2:off + 2 + 2 * u8(page, off + 1)]
                        istd, body = u16(one, 0), one[2:]
                if fcs[i] < fcs[i + 1]:
                    out.append((fcs[i], fcs[i + 1], istd, body))
        out.sort(key=lambda r: r[0])
        return out, [r[0] for r in out]

    @staticmethod
    def _at(runs, fc):
        """(first, last, style, commands) at this place, or a gap up to the next run."""
        rows, starts = runs
        i = bisect.bisect_right(starts, fc) - 1
        if i >= 0 and rows[i][0] <= fc < rows[i][1]:
            return rows[i]
        end = starts[i + 1] if i + 1 < len(starts) else 1 << 32
        return fc, end, 0, b""

    # ---------------------------------------------------------------- text
    def pieces(self):
        """[(first position, count, place in the file, bytes for a character, extra commands)]"""
        clx = self.part("clx")
        total = sum(self.sizes)
        extra, i = [], 0
        while i < len(clx) and clx[i] == 1:
            n = u16(clx, i + 1)
            extra.append(clx[i + 3:i + 3 + n])
            i += 3 + n
        out = []
        if i < len(clx) and clx[i] == 2:
            plc = clx[i + 5:i + 5 + u32(clx, i + 1)]
            n = (len(plc) - 4) // 12
            cps = struct.unpack_from("<%dI" % (n + 1), plc, 0) if n > 0 else ()
            for k in range(n):
                fc, prm = struct.unpack_from("<IH", plc, 4 * (n + 1) + 8 * k + 2)
                more = extra[prm >> 1] if prm & 1 and prm >> 1 < len(extra) else b""
                width = 2 if self.wide else 1
                if not self.old and fc & 0x40000000:
                    fc, width = (fc & 0x3FFFFFFF) // 2, 1
                if cps[k + 1] > cps[k]:
                    out.append((cps[k], cps[k + 1] - cps[k], fc, width, more))
        if not out:
            first, last = u32(self.main, 0x18), u32(self.main, 0x1C)
            width = 2 if self.wide and u16(self.main, 0x0A) & 0x1000 else 1
            out = [(0, min(total or last - first, max(0, last - first) // width), first, width, b"")]
        return out

    def look(self, istd_para, body, more):
        """What the commands of a run say, over the style of the paragraph: {name: value}"""
        key = istd_para, body, more
        got = self._cache.get(key)
        if got is not None:
            return got
        base = self._char_style(istd_para)
        out = dict(base)
        cmds = _sprms(body, self.old) + (_sprms(more, self.old) if more else [])
        for name, v in cmds:
            if name == "style":
                under = self._char_style(v & 0xFFFF, own=True)
                out.update(under)
                base = dict(base, **under)
            elif name == "plain":
                out = dict(base)
            elif name in _TOGGLES or name in ("hidden", "deleted", "special", "code"):
                out[name] = base.get(name, 0) if v == 0x80 else not base.get(name, 0) if v == 0x81 else bool(v)
            else:
                out[name] = v
        self._cache[key] = out
        return out

    def _char_style(self, istd, own=False):
        chain, seen = [], 0
        while istd < len(self.styles) and seen < 12:
            chain.append(self.styles[istd])
            istd, seen = self.styles[istd].base, seen + 1
        out = {}
        for s in reversed(chain):
            for name, v in s.char:
                if name in _TOGGLES or name in ("hidden", "deleted", "special"):
                    out[name] = bool(v) if v < 2 else out.get(name, False) if v == 0x80 else not out.get(name, False)
                elif name in ("u", "font"):
                    out[name] = v
        return out

    def para(self, istd, body, more):
        chain, i, seen = [], istd, 0
        while i < len(self.styles) and seen < 12:
            chain.append(self.styles[i])
            i, seen = self.styles[i].base, seen + 1
        out = {"sti": chain[0].sti if chain else -1, "chain": [s.sti for s in chain], "istd": istd,
               "name": chain[0].name.lower() if chain else ""}
        for s in reversed(chain):
            out.update(s.para)
        cmds = _sprms(body, self.old)
        for name, v in list(cmds):
            if name == "huge":                  # the commands did not fit and lie in another stream
                data = self.ole.get("data", b"")
                cmds += _sprms(data[v + 2:v + 2 + u16(data, v)], self.old)
        out.update(cmds + (_sprms(more, self.old) if more else []))
        return out

    def _decode(self, raw, width, font):
        if width == 2:
            return raw.decode("utf-16-le", "replace")
        if self.old:
            charset = self.fonts[font][1] if font is not None and font < len(self.fonts) else 0
            return oldfile.decode_bytes(raw, oldfile.CHARSETS.get(charset) or self.codec)
        return oldfile.decode_bytes(raw, "cp1252")

    def paragraphs(self, first, last):
        """[(text with looks [(text, look)], properties, sign of the end)] of a part of the text."""
        runs = []                   # of the paragraph that is being read
        for start, count, fc, width, more in self.pieces():
            a, b = max(start, first), min(start + count, last)
            if a >= b:
                continue
            pos, end = fc + (a - start) * width, min(fc + (b - start) * width, len(self.main))
            while pos < end:
                _s, stop, istd, body = self._at(self.paras, pos)
                stop = min(end, max(stop, pos + width))
                stop -= (stop - pos) % width
                p = None
                while pos < stop:
                    _s, cend, _x, cbody = self._at(self.chars, pos)
                    cend = min(stop, max(cend, pos + width))
                    cend += -(cend - pos) % width
                    look = self.look(istd, cbody, more)
                    text = self._decode(self.main[pos:cend], width, look.get("font"))
                    pos = cend
                    for bit in re.findall("[^\r\x07\x0c]+|[\r\x07\x0c]", text):
                        if bit in "\r\x07\x0c":
                            p = p or self.para(istd, body, more)
                            yield runs, p, bit
                            runs = []
                        else:
                            runs.append((bit, look))
        if runs:
            yield runs, {"sti": -1, "chain": [], "istd": 0, "name": ""}, "\r"

    # ---------------------------------------------------------------- blocks
    def blocks(self):
        ends = [0]
        for n in self.sizes:
            ends.append(ends[-1] + n)
        self.notes = [0, 0]
        ends_notes = set(self._refs("end"))
        out = self._part(0, ends[1], ends_notes)
        tail = []
        for i, name in ((1, "fndtxt"), (5, "endtxt")):
            if self.sizes[i]:
                tail += self._notes(ends[i], ends[i + 1], name, len(tail))
        if tail:
            out += [("hr",)] + tail
        if self.sizes[6]:
            boxes = [b for b in self._part(ends[6], ends[7], ()) if b[0] != "page"]
            out += [("hr",)] * bool(boxes) + boxes
        if self.sizes[2]:
            text = "".join(t for runs, _p, _e in self.paragraphs(ends[2], ends[3]) for t, _l in runs)
            if re.search(r"\w", re.sub("\x13[^\x14\x15]*\x14?[^\x15]*\x15|[\x00-\x1f\\d]", "", text)):
                self.lost.add(_("headers and footers"))
        if self.sizes[4]:
            self.lost.add(_("comments"))
        return out

    def _refs(self, name):
        plc = self.part(name)
        n = (len(plc) - 4) // 6 if plc else 0
        return struct.unpack_from("<%dI" % (n + 1), plc, 0)[:n] if n > 0 else ()

    def _notes(self, first, last, name, before):
        """Footnotes become paragraphs at the end: "[1] text"."""
        plc = self.part(name)
        n = len(plc) // 4
        cps = list(struct.unpack_from("<%dI" % n, plc, 0)) if n else []
        if len(cps) < 3:
            cps = [0, last - first]
        else:
            cps = cps[:-1]
        out = []
        for i in range(len(cps) - 1):
            body = self._part(first + cps[i], min(last, first + cps[i + 1]), ())
            spans = []
            for b in body:
                part = b[-1] if b[0] in ("p", "li", "h", "q") else []
                spans += ([("\n", "", None)] if spans and part else []) + list(part)
            if spans:
                spans[0] = (spans[0][0].lstrip(" \t"),) + spans[0][1:]
                out.append(("p", "", [("[%d] " % (before + i + 1), "", None)] + spans))
        return out

    def _part(self, first, last, ends_notes):
        b = oldfile.Builder()
        fields = []                 # open fields: [instruction, in the result?, link]
        for runs, p, end in self.paragraphs(first, last):
            spans = []
            for text, look in runs:
                if look.get("deleted") or look.get("hidden"):
                    if look.get("deleted"):
                        self.lost.add(_("marks of changes"))
                    text = "".join(ch for ch in text if ch in "\x13\x14\x15")
                    if not text:
                        continue
                marks = "".join(m for m in "bisu" if look.get(m))
                font = look.get("font")
                if font is not None and font < len(self.fonts) and re.match(r"Courier|Consolas|.*Mono", self.fonts[font][0]):
                    marks += "c"
                self._text(text, marks, look, fields, spans)
            self._paragraph(b, spans, p, end)
        return b.done()

    def _text(self, text, marks, look, fields, spans):
        buf = []

        def flush():
            if buf:
                link = next((f[2] for f in reversed(fields) if f[2]), None)
                spans.append(("".join(buf), marks.replace("u", "") if link else marks, link))
                del buf[:]
        for ch in text:
            if ch == "\x13":
                flush()
                fields.append(["", False, None])
            elif ch == "\x14":
                if fields:
                    f = fields[-1]
                    f[1], f[2] = True, oldfile.field_link(f[0])
            elif ch == "\x15":
                flush()
                if fields:
                    fields.pop()
            elif fields and not fields[-1][1]:
                fields[-1][0] += ch
            elif any(not f[1] for f in fields):
                pass                # the result of a field inside of an instruction
            elif ch >= " " and ch not in "\xad\x7f":
                if look.get("special") and "symbol" in look and ch == "(":
                    ch = oldfile.symbol(look["symbol"] >> 16, self._font_name(look["symbol"] & 0xFFFF))
                elif ch >= "\uf000" and ch <= "\uf0ff":
                    ch = oldfile.symbol(ord(ch), self._font_name(look.get("font")))
                buf.append(ch)
            elif ch in "\t\x0b":
                buf.append("\t" if ch == "\t" else "\n")
            elif ch == "\x1e":
                buf.append("\u2011")
            elif ch == "\x02" and look.get("special"):
                self.notes[0] += 1
                buf.append("[%d]" % self.notes[0])
            elif ch in "\x01\x08" and look.get("special"):
                self.lost.add(_("pictures"))
        flush()

    def _font_name(self, n):
        return self.fonts[n][0] if n is not None and n < len(self.fonts) else ""

    def _paragraph(self, b, spans, p, end):
        if p.get("row") and end == "\x07" or p.get("row") and p.get("table"):
            b.end_row()
            return
        align = {1: "c", 2: "r"}.get(p.get("jc"), "")
        if p.get("table") or p.get("depth"):
            b.in_cell(spans, align)
            if end == "\x07":
                b.end_cell()
            return
        if p.get("page"):
            b.page()
        level = next((s for s in p["chain"] if 1 <= s <= 9), 0) or (p.get("outline", 9) + 1 if p.get("outline", 9) < 9 else 0)
        if p["sti"] == 62:
            level = 1
        if level:
            b.heading(min(level, 6), spans)
        elif p.get("list") and p["list"] < 2047 and self._list(b, spans, p):
            pass
        elif p["sti"] in (48, 54, 55, 56, 57):
            b.item(0, None, spans)
        else:
            left = p.get("left", 0)
            left = left - 65536 if left > 32767 else left
            b.paragraph(spans, align or (str(min(left // 120, 60)) if left // 120 >= 16 else ""))
        if end == "\x0c":
            b.page()

    def _list(self, b, spans, p):
        n, depth = p["list"], p.get("level", 0)
        levels = self.lists.get(self.overrides[n - 1]) if n <= len(self.overrides) else None
        if not levels:
            return False
        nfc, start = levels[min(depth, len(levels) - 1)]
        b.item(depth, None if nfc in (23, 255) else b.count(self.overrides[n - 1], depth, start), spans)
        return True


def read_plain(data):
    """Word for Windows 1 and 2, Word for DOS and Microsoft Write: the text without its looks."""
    if data[:2] in (b"\xdb\xa5", b"\x9b\xa5"):
        first, last = u32(data, 0x18), u32(data, 0x1C)
        codec = oldfile.codec_of_language(u16(data, 6))
    else:
        first, last = 128, u32(data, 14)
        codec = "cp1252" if u16(data, 96) else "cp437"     # only Write tells the count of its pages here
        if codec == "cp437" and b"\r\n" not in data[first:last]:
            raise FormatError(_("The file is damaged or is not a document"))
    raw = data[first:last]
    if codec == "cp1252" and sum(0xC0 <= c for c in raw) > len(raw) // 4:
        codec = "cp1251"
    b = oldfile.Builder()
    text = re.sub("\x13[^\x14\x15]*\x14?|\x15", "", oldfile.decode_bytes(raw, codec))
    for ln in re.split("\r\n?|\x07", text):
        for i, part in enumerate(ln.split("\x0c")):
            if i:
                b.page()
            b.paragraph([(re.sub("[\x00-\x08\x0e-\x1f]", "", part).replace("\x0b", "\n"), "", None)])
    return b.done(), "", [_("fonts and colors")]


def read(data):
    """(blocks, title, names of what is lost)"""
    r = Reader(data)
    blocks = r.blocks()
    return blocks, oldfile.title(data), sorted(r.lost)
