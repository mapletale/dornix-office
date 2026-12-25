"""What the readers of old files share: streams of an OLE file, code pages, building of blocks."""

import io
import re

from ded.i18n import _

from .base import FormatError

OLE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

# charsets of fonts in Windows
CHARSETS = {77: "mac_roman", 128: "cp932", 129: "cp949", 134: "gb18030", 136: "cp950", 161: "cp1253", 162: "cp1254",
            163: "cp1258", 177: "cp1255", 178: "cp1256", 186: "cp1257", 204: "cp1251", 222: "cp874", 238: "cp1250"}
# languages whose old files are not in the western code page
_LANGUAGES = {0x19: "cp1251", 0x22: "cp1251", 0x23: "cp1251", 0x02: "cp1251", 0x2F: "cp1251", 0x3F: "cp1251",
              0x15: "cp1250", 0x05: "cp1250", 0x0E: "cp1250", 0x1B: "cp1250", 0x18: "cp1250", 0x24: "cp1250",
              0x08: "cp1253", 0x1F: "cp1254", 0x0D: "cp1255", 0x01: "cp1256", 0x25: "cp1257", 0x26: "cp1257",
              0x27: "cp1257", 0x11: "cp932", 0x12: "cp949", 0x04: "gb18030", 0x1E: "cp874"}
# letters of the font Symbol that are met most; Wingdings are bullets and boxes
_SYMBOL = dict(zip(b"abgdezhqiklmnxoprstufcywGDQLXPSFYW", "αβγδεζηθικλμνξοπρστυφχψωΓΔΘΛΞΠΣΦΨΩ"))
_SYMBOL.update({0xB7: "•", 0xA7: "♣", 0xAE: "→", 0xAC: "←", 0xAD: "↑", 0xAF: "↓", 0xB3: "≥", 0xA3: "≤", 0xB9: "≠", 0xBB: "≈",
                0xB1: "±", 0xB4: "×", 0xB8: "÷", 0xA5: "∞", 0xB0: "°", 0xD6: "√", 0xE5: "∑", 0xF2: "∫", 0xCE: "∈", 0xDE: "⇒",
                0xDB: "⇔", 0xB2: "″", 0xA2: "′", 0xD2: "®", 0xD3: "©", 0xD4: "™", 0x2D: "−", 0x22: "∀", 0x24: "∃"})
_WINGDINGS = {0xFC: "✓", 0xFB: "✗", 0xFE: "☑", 0xFD: "☒", 0xA8: "☐", 0x6F: "☐", 0x71: "❑", 0xE0: "→", 0xDF: "←", 0xE8: "→",
              0xF0: "⇨", 0x4A: "☺", 0x4C: "☹", 0x28: "☎", 0x2A: "✉", 0xD8: "➢", 0x46: "☞", 0xAB: "★"}


def u8(b, i):
    return b[i] if 0 <= i < len(b) else 0


def u16(b, i):
    return int.from_bytes(b[i:i + 2], "little") if i >= 0 else 0


def u32(b, i):
    return int.from_bytes(b[i:i + 4], "little") if i >= 0 else 0


def codec_of_language(lid):
    return _LANGUAGES.get(lid & 0x3FF, "cp1252") if lid != 0x404 else "cp950"


def decode_bytes(raw, codec):
    """Text in an old code page. Python knows no letters for a few bytes of these, Windows does."""
    try:
        return raw.decode(codec)
    except (UnicodeDecodeError, LookupError):
        if codec == "cp1252":
            return "".join(bytes((c,)).decode("cp1252", "ignore") or chr(c) for c in raw)
        return raw.decode(codec if codec else "cp1252", "replace")


def symbol(code, font=""):
    """A letter of a font of pictures, as an ordinary one."""
    code &= 0xFF if code >= 0xF000 or code < 256 else 0xFFFF
    if code > 255:
        return chr(code) if code < 0xD800 else "•"
    if font.lower().startswith("symbol"):
        return _SYMBOL.get(code) or (chr(code) if 32 <= code < 127 else "•")
    if "ding" in font.lower():
        return _WINGDINGS.get(code, "•")
    return _SYMBOL.get(code) or (chr(code) if 32 <= code < 127 else "•")


def field_link(instruction):
    """The address of a HYPERLINK field, or None."""
    m = re.match(r'\s*HYPERLINK\s+(\\l\s+)?(?:"([^"]*)"|(\S+))', instruction)
    if not m or m.group(1):
        return None
    url = (m.group(2) or m.group(3) or "").strip()
    return url if url and not url.startswith("\\") else None


# ================================================================ OLE
def open_ole(data):
    import olefile
    try:
        return olefile.OleFileIO(io.BytesIO(data))
    except Exception:               # it raises everything there is on damaged files
        raise FormatError(_("The file is damaged or is not a document"))


def streams(data):
    """{name in small letters: bytes} of the upper level; streams that cannot be read are left out."""
    ole = open_ole(data)
    out = {}
    for path in ole.listdir():
        if len(path) == 1:
            try:
                out[path[0].lower()] = ole.openstream(path).read()
            except Exception:
                continue
    return out


def names(data):
    try:
        return {"/".join(p) for p in open_ole(data).listdir(storages=True)}
    except Exception:
        return set()


def title(data):
    """The title in the properties of an OLE file."""
    try:
        ole = open_ole(data)
        meta = ole.get_metadata()
        raw = meta.title or b""
        page = (meta.codepage or 1252) & 0xFFFF
        text = raw if isinstance(raw, str) else raw.decode("utf-8" if page == 65001 else "utf-16-le" if page == 1200 else "cp%d" % page,
                                                           "replace")
        return re.sub(r"[\x00-\x1f]+", " ", text).strip()
    except Exception:
        return ""


# ================================================================ blocks
class Builder:
    """Collects the blocks of markup.py from paragraphs that come one after another."""

    def __init__(self):
        self.out = []
        self.rows, self.row, self.cell = [], [], None
        self.aligns = {}
        self.counters = {}

    # tables
    def in_cell(self, spans, align=""):
        """A paragraph of a cell."""
        if self.cell is None:
            self.cell = []
            if align:
                self.aligns.setdefault(len(self.row), align)
        elif self.cell and spans:
            self.cell.append(("\n", "", None))
        self.cell += spans

    def end_cell(self):
        self.row.append(self.cell or [])
        self.cell = None

    def end_row(self):
        if self.cell:
            self.end_cell()
        self.cell = None
        if self.row:
            self.rows.append(self.row)
        self.row = []

    def _table(self):
        if self.cell or self.row:
            self.end_row()
        rows, self.rows, self.row, self.cell = self.rows, [], [], None
        aligns, self.aligns = self.aligns, {}
        rows = [[_joined(c) for c in r] for r in rows]
        if not any(c for r in rows for c in r):
            return
        n = max(map(len, rows))
        if n == 1 and len(rows) == 1:               # a frame around a text
            self.out.append(("p", "", rows[0][0]))
            return
        while n > 1 and not any(len(r) == n and r[-1] for r in rows):       # empty columns at the end
            n -= 1
            rows = [r[:n] for r in rows]
        rows = [r + [[]] * (n - len(r)) for r in rows]
        rows[0] = [[(t, m.replace("b", ""), k) for t, m, k in c] for c in rows[0]]
        self.out.append(("table", rows, [aligns.get(i, "") for i in range(n)]))

    # paragraphs
    def _add(self, spans, make):
        if self.rows or self.row or self.cell is not None:
            self._table()
        spans = _joined(spans)
        if "".join(s[0] for s in spans).strip():
            self.out.append(make(spans))

    def block(self, block):
        """Any other block."""
        if self.rows or self.row or self.cell is not None:
            self._table()
        self.out.append(block)

    def code(self, text):
        """Lines of a program; those that come one after another are one block."""
        if self.rows or self.row or self.cell is not None or not self.out or self.out[-1][0] != "code":
            self.block(("code", []))
        self.out[-1][1].extend(text.split("\n"))

    def heading(self, level, spans):
        self._add([(t.replace("\n", " "), m.replace("b", ""), k) for t, m, k in spans], lambda s: ("h", level, s))

    def paragraph(self, spans, align=""):
        self._add(spans, lambda s: ("p", align, s))

    def item(self, depth, number, spans):
        self._add(spans, lambda s: ("li", depth, number, s))

    def count(self, key, depth, start=1):
        """The next number of a numbered list."""
        c = self.counters.setdefault(key, {})
        c[depth] = c.get(depth, start - 1) + 1
        for d in [d for d in c if d > depth]:
            del c[d]
        return c[depth]

    def page(self):
        if self.rows or self.row or self.cell is not None:
            self._table()
        if self.out and self.out[-1][0] != "page":
            self.out.append(("page",))

    def done(self):
        if self.rows or self.row or self.cell is not None:
            self._table()
        while self.out and self.out[-1][0] == "page":
            self.out.pop()
        from .markup import _tidy_depths
        _tidy_depths(self.out)
        return self.out


def _joined(spans):
    from .markup import _join
    return _join([s for s in spans if s[0]])
