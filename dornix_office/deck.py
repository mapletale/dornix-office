"""Presentations: slides as Markdown, read from PPTX and ODP, written as PPTX, Markdown and HTML."""

import html
import os
import re
import struct
from xml.sax.saxutils import quoteattr

from ded.i18n import _
from ded.textutil import display_width

from . import markup
from .base import FileDoc
from .markup import _BAD, _HEADER, _join, _q, _x, _zip, plain, read_xml

COLUMNS = "|||"             # a line between two columns of a slide
PICTURE = re.compile(r"!\[([^\]]*)\]\(([^)\n]+)\)\s*$")

# name: background, text, title, accent
THEMES = {
    "Light": ("FFFFFF", "262626", "1F3864", "2F6FDE"),
    "Dark": ("1E2430", "E8EAED", "FFFFFF", "F2A93B"),
    "Blue": ("123B7A", "FFFFFF", "FFE08A", "7FB2FF"),
    "Green": ("F4F9F1", "24352A", "1E6B3A", "4CA66B"),
    "Warm": ("FFF8EC", "3A2E25", "A33B20", "D9822B"),
    "Paper": ("FAFAF7", "111111", "111111", "777777"),
}


def theme_names():
    return {"Light": _("Light"), "Dark": _("Dark"), "Blue": _("Blue"), "Green": _("Green"), "Warm": _("Warm"),
            "Paper": _("Black and white")}


class Slide:
    """Never changed in place: see copy()."""

    FIELDS = {"title": "", "body": "", "notes": "", "cover": False, "hidden": False}
    __slots__ = tuple(FIELDS)

    def __init__(self, **kw):
        for k, v in self.FIELDS.items():
            setattr(self, k, kw.get(k, v))

    def copy(self, **kw):
        return Slide(**dict({k: getattr(self, k) for k in self.FIELDS}, **kw))

    def __eq__(self, other):
        return isinstance(other, Slide) and all(getattr(self, k) == getattr(other, k) for k in self.FIELDS)

    def columns(self):
        """[body] or [left, right]"""
        parts = re.split(r"(?m)^\s*\|\|\|\s*$", self.body)
        return [parts[0], "\n".join(parts[1:])] if len(parts) > 1 else parts


class Deck(FileDoc):
    EXT = ".pptx"
    kind = "slides"

    def __init__(self, path=None):
        super().__init__(path)
        self.slides = (Slide(cover=True),)
        self.at = 0
        self.theme = "Light"
        self.media = {}             # name: bytes of a picture

    @property
    def slide(self):
        return self.slides[self.at]

    def place(self):
        return self.at

    def go(self, place):
        self.at = min(place, len(self.slides) - 1)

    def is_empty(self):
        return self.slides == (Slide(cover=True),)

    def load(self, data, ext):
        if ext in (".md", ".markdown", ".txt"):
            self.slides = from_markdown(markup_text(data))
        elif not data:
            return
        else:
            from .formats import read_slides
            self.slides, self.media, theme, _own, lost = read_slides(data, ext)
            self.theme = theme if theme in THEMES else "Light"
            self.lossy = lost or False
        self.slides = self.slides or (Slide(cover=True),)
        self.at = min(self.at, len(self.slides) - 1)

    def dump(self, ext):
        if ext in (".md", ".markdown"):
            return (to_markdown(self.slides) + "\n").encode("utf-8", "replace")
        if ext == ".html":
            return to_html(self).encode("utf-8", "replace")
        return write_pptx(self)

    def losses(self, ext):
        if ext == ".md" and self.media:
            return _("Markdown keeps only the names of the pictures, not the pictures.")
        return None

    def picture(self, name):
        """Bytes of a picture: from the presentation or from the disk; None if there is none."""
        if name in self.media:
            return self.media[name]
        if "://" in name:
            return None
        folder = os.path.dirname(os.path.abspath(self.path)) if self.path else os.getcwd()
        try:
            path = os.path.join(folder, os.path.expanduser(name))
            if os.path.getsize(path) > 50 << 20:
                return None
            with open(path, "rb") as f:
                return f.read()
        except (OSError, ValueError):
            return None

    # changes, inside of "with doc.edit():"
    def change(self, **kw):
        new = self.slide.copy(**kw)
        if new != self.slide:
            self.assign(self, "slides", self.slides[:self.at] + (new,) + self.slides[self.at + 1:])

    def insert(self, at, *slides):
        self.assign(self, "slides", self.slides[:at] + tuple(slides) + self.slides[at:])
        self.at = at

    def delete(self, at):
        rest = self.slides[:at] + self.slides[at + 1:]
        self.assign(self, "slides", rest or (Slide(),))
        self.at = min(at, len(self.slides) - 1)

    def move(self, step):
        j = self.at + step
        if 0 <= j < len(self.slides):
            s = list(self.slides)
            s[self.at], s[j] = s[j], s[self.at]
            self.assign(self, "slides", tuple(s))
            self.at = j


def markup_text(data):
    from ded import encodings
    return encodings.decode(data)[0].lstrip("\ufeff").replace("\r\n", "\n")


# ================================================================ Markdown
def to_markdown(slides):
    out = []
    for s in slides:
        part = [("# " if s.cover else "## ") + s.title] if s.title or s.cover else []
        if s.body.strip():
            part.append(s.body.strip("\n"))
        if s.notes.strip():
            part.append("Note:\n" + s.notes.strip("\n"))
        out.append("\n\n".join(part))
    return "\n\n---\n\n".join(out)


def from_markdown(text):
    """Slides are separated by --- ; without these every heading begins a new one."""
    text = re.sub(r"\A---\n.*?\n---\n", "", text, flags=re.S) if re.match(r"---\n(?:[\w-]+:.*\n|\s*\n)+---\n", text) else text
    parts, cur, fence, ruled = [], [], None, False
    lines = text.split("\n")
    for i, ln in enumerate(lines):
        s = ln.strip()
        if fence:
            fence = None if s.startswith(fence) else fence
        elif s.startswith(("```", "~~~")):
            fence = s[:3]
        elif re.match(r"(-{3,}|\*{3,}|_{3,})$", s) and (i == 0 or not lines[i - 1].strip()):
            parts.append(cur)
            cur, ruled = [], True
            continue
        cur.append(ln)
    parts.append(cur)
    if not ruled:
        parts, cur, fence = [], [], None
        for ln in lines:
            s = ln.strip()
            if fence:
                fence = None if s.startswith(fence) else fence
            elif s.startswith(("```", "~~~")):
                fence = s[:3]
            elif re.match(r"#{1,2}\s", s) and any(x.strip() for x in cur):
                parts.append(cur)
                cur = []
            cur.append(ln)
        parts.append(cur)
    out = []
    for i, part in enumerate(parts):
        body = "\n".join(part).strip("\n")
        if not body.strip() and len(parts) > 1:
            continue
        title, cover, notes = "", False, ""
        m = re.match(r"\s*(#{1,3})\s+(.*?)\s*#*\s*(?:\n|$)", body)
        if m:
            title, cover, body = m.group(2), len(m.group(1)) == 1, body[m.end():]
        m = re.search(r"(?m)^(?:Notes?|Заметки|Remarques?)\s*:[ \t]*\n?|^\?\?\?[ \t]*\n", body)
        if m:
            notes, body = body[m.end():].strip("\n"), body[:m.start()]
        if cover and i and re.search(r"(?m)^\s*([-*+]|\d+[.)])\s", body):
            cover = False
        out.append(Slide(title=title, body=body.strip("\n"), notes=notes, cover=cover))
    return tuple(out)


# ================================================================ parts of a slide
def chunks(text):
    """[("text", blocks), ("code", lines), ("table", block), ("picture", alt, name)]"""
    out = []
    buf = []

    def flush():
        if any(ln.strip() for ln in buf):
            for b in markup.parse("\n".join(buf)):
                if b[0] == "code":
                    out.append(("code", b[1]))
                elif b[0] == "table":
                    out.append(("table", b))
                elif b[0] in ("page", "hr"):
                    continue
                elif out and out[-1][0] == "text":
                    out[-1][1].append(b)
                else:
                    out.append(("text", [b]))
        del buf[:]
    fence = None
    for ln in text.split("\n"):
        s = ln.strip()
        if fence:
            fence = None if s.startswith(fence) else fence
        elif s.startswith(("```", "~~~")):
            fence = s[:3]
        m = PICTURE.match(s) if not fence else None
        if m:
            flush()
            out.append(("picture", m.group(1), m.group(2).strip()))
        elif not fence and s and not markup._ITEM.match(ln) and buf and buf[-1].strip() and not s.startswith((">", "|", "`", "~")) \
                and not markup._ITEM.match(buf[-1]) and not buf[-1].strip().startswith((">", "|", "`", "~", "#")):
            buf[-1] = buf[-1].rstrip() + "  "       # on a slide every line stays a line
            buf.append(ln)
        else:
            buf.append(ln)
    flush()
    return out


def picture_size(data):
    """(width, height, extension) of a PNG, JPEG or GIF, or None."""
    if data[:8] == b"\x89PNG\r\n\x1a\n" and len(data) > 24:
        return struct.unpack(">II", data[16:24]) + ("png",)
    if data[:6] in (b"GIF87a", b"GIF89a"):
        return struct.unpack("<HH", data[6:10]) + ("gif",)
    if data[:2] == b"\xff\xd8":
        i = 2
        while i + 9 < len(data):
            if data[i] != 0xFF:
                i += 1
                continue
            m = data[i + 1]
            if m in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                h, w = struct.unpack(">HH", data[i + 5:i + 9])
                return w, h, "jpeg"
            if m == 0xFF or 0xD0 <= m <= 0xD9 or m == 1:
                i += 1 if m == 0xFF else 2
                continue
            i += 2 + struct.unpack(">H", data[i + 2:i + 4])[0]
    return None


# ================================================================ PPTX: writing
_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS = 'xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"' % (_A, _R, _P)
_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
SW, SH = 12192000, 6858000
MONO = '<a:latin typeface="Courier New"/><a:cs typeface="Courier New"/>'


def _run(text, marks, link, links, size=None, color=None):
    attr = ' lang="ru-RU"' if re.search("[а-яё]", text, re.I) else ' lang="en-US"'
    attr += ' sz="%d"' % size if size else ""
    for m, a in (("b", ' b="1"'), ("i", ' i="1"'), ("u", ' u="sng"'), ("s", ' strike="sngStrike"')):
        attr += a if m in marks else ""
    inner = '<a:solidFill><a:schemeClr val="%s"/></a:solidFill>' % color if color else ""
    inner += MONO if "c" in marks else ""
    if link and re.match(r"(https?|mailto|ftp):", link):
        inner += '<a:hlinkClick r:id="%s"/>' % links.setdefault(link, "rIdL%d" % (len(links) + 1))
    pr = "<a:rPr%s>%s</a:rPr>" % (attr, inner) if inner else "<a:rPr%s/>" % attr
    out = []
    for i, line in enumerate(text.split("\n")):
        if i:
            out.append("<a:br>%s</a:br>" % pr)
        if line:
            out.append("<a:r>%s<a:t>%s</a:t></a:r>" % (pr, _x(line.replace("\t", "    "))))
    return "".join(out)


def _para(spans, links, pr="", size=None, color=None, bold=False):
    return "<a:p>%s%s</a:p>" % (pr, "".join(_run(t, m + ("b" if bold and "b" not in m else ""), k, links, size, color)
                                            for t, m, k in spans))


def _text_paras(blocks, links, size):
    out = []
    for b in blocks:
        kind = b[0]
        if kind == "li":
            d = min(b[1], 7)
            step = size * 150
            bullet = '<a:buFont typeface="Arial"/><a:buChar char="%s"/>' % "•–▪"[d % 3] if b[2] is None else \
                '<a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"%s/>' % (' startAt="%d"' % b[2] if b[2] > 1 else "")
            small = max(1200, size - 200 * d)
            out.append(_para(b[3], links, '<a:pPr lvl="%d" marL="%d" indent="-%d">%s</a:pPr>' % (d, step * (d + 1), step, bullet), small))
        elif kind == "h":
            out.append(_para(b[2], links, '<a:pPr marL="0" indent="0"><a:buNone/></a:pPr>', size + 200, "accent1", True))
        elif kind == "q":
            out.append(_para([(t, m if "i" in m else m + "i", k) for t, m, k in b[1]], links,
                             '<a:pPr marL="%d" indent="0"><a:buNone/></a:pPr>' % (size * 150), size))
        elif kind == "p":
            algn = {"c": ' algn="ctr"', "r": ' algn="r"'}.get(b[1], "")
            out.append(_para(b[2], links, '<a:pPr marL="0" indent="0"%s><a:buNone/></a:pPr>' % algn, size))
    return "".join(out)


def _lines(blocks, chars):
    """How many lines the text takes if a line holds so many letters."""
    n = 0
    for b in blocks:
        for ln in plain(b[-1]).split("\n"):
            n += max(1, -(-display_width(ln) // max(8, chars - (4 + 3 * b[1] if b[0] == "li" else 0))))
        n += 0.35
    return n


def _fit(blocks, w, h):
    """The biggest size of letters (in 1/100 of a point) with which the text fits."""
    for size in (2800, 2400, 2000, 1800, 1600, 1400, 1200, 1000):
        chars = int(w / (size * 127 * 0.52))
        if _lines(blocks, chars) * size * 127 * 1.2 <= h:
            return size
    return 1000


def _shape(n, name, x, y, w, h, body, ph="", anchor="t"):
    pos = '<a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>' % (x, y, w, h)
    return ('<p:sp><p:nvSpPr><p:cNvPr id="%d" name=%s/><p:cNvSpPr%s><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>%s</p:nvPr></p:nvSpPr>'
            '<p:spPr>%s%s</p:spPr><p:txBody><a:bodyPr wrap="square" anchor="%s"><a:normAutofit/></a:bodyPr><a:lstStyle/>%s</p:txBody></p:sp>'
            % (n, quoteattr(name), "" if ph else ' txBox="1"', ph, pos, "" if ph else '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>',
               anchor, body or "<a:p/>")).replace('<a:spLocks noGrp="1"/>' if not ph else "\0", "")


def _table(n, block, x, y, w, h, links):
    rows, align = block[1], block[2]
    cols = len(align)
    widths = [max(4, min(40, max(display_width(plain(r[k])) for r in rows))) for k in range(cols)]
    widths = [w * k // sum(widths) for k in widths]
    size = 1800
    while size > 900 and len(rows) * size * 127 * 1.9 > h:
        size -= 100
    rh = min(h // len(rows), int(size * 127 * 2.1))
    out = ['<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="%d" name="Table %d"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/>'
           '</p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></p:xfrm><a:graphic>'
           '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"/><a:tblGrid>%s</a:tblGrid>'
           % (n, n, x, y, w, rh * len(rows), "".join('<a:gridCol w="%d"/>' % k for k in widths))]
    line = "".join('<a:%s w="9525"><a:solidFill><a:schemeClr val="tx1"><a:alpha val="35000"/></a:schemeClr></a:solidFill></a:%s>' % (s, s)
                   for s in ("lnL", "lnR", "lnT", "lnB"))
    for i, r in enumerate(rows):
        out.append('<a:tr h="%d">' % rh)
        for k, cell in enumerate(r):
            pr = '<a:pPr marL="0" indent="0"%s><a:buNone/></a:pPr>' % {"c": ' algn="ctr"', "r": ' algn="r"'}.get(align[k], "")
            fill = '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>' if i == 0 else "<a:noFill/>"
            out.append('<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>%s</a:txBody><a:tcPr anchor="ctr">%s%s</a:tcPr></a:tc>' % (
                _para(cell, links, pr, size, "bg1" if i == 0 else "tx1", i == 0), line, fill))
        out.append("</a:tr>")
    out.append("</a:tbl></a:graphicData></a:graphic></p:graphicFrame>")
    return "".join(out)


def _slide_xml(deck, slide, pictures):
    """(XML, {link: id}, [names of pictures that are used])"""
    links, used = {}, []
    shapes = []
    n = [2]

    def add(xml):
        shapes.append(xml)
        n[0] += 1

    title = markup.parse_inline(slide.title)
    if slide.cover:
        size = 4800 if display_width(slide.title) < 45 else 3600
        add(_shape(n[0], "Title 1", 1000000, 1700000, SW - 2000000, 1700000,
                   _para(title, links, '<a:pPr algn="ctr"/>', size), '<p:ph type="ctrTitle"/>', "b"))
        region = (1000000, 3600000, SW - 2000000, 2300000)
    else:
        size = 3600 if display_width(slide.title) < 50 else 2800
        add(_shape(n[0], "Title 1", 700000, 380000, SW - 1400000, 950000, _para(title, links, "", size), '<p:ph type="title"/>', "ctr"))
        region = (700000, 1500000, SW - 1400000, 4800000)
    cols = slide.columns()
    x, y, w, h = region
    gap = 400000
    regions = [region] if len(cols) == 1 else [(x, y, (w - gap) // 2, h), (x + (w + gap) // 2, y, (w - gap) // 2, h)]
    ph = 1
    for text, (x, y, w, h) in zip(cols, regions):
        parts = chunks(text)
        weights = []
        for p in parts:
            if p[0] == "text":
                weights.append(max(1.0, _lines(p[1], int(w / 125000))))
            elif p[0] == "code":
                weights.append(len(p[1]) * 0.7 + 1)
            elif p[0] == "table":
                weights.append(len(p[1][1]) * 1.4)
            else:
                weights.append(7)
        total = sum(weights) or 1
        first_text = True
        for p, wt in zip(parts, weights):
            ph_h = int((h - 120000 * (len(parts) - 1)) * wt / total)
            if p[0] == "text":
                blocks = p[1]
                size = _fit(blocks, w - 200000, ph_h - 100000)
                if slide.cover:
                    size = min(size, 2400)
                    blocks = [("p", "c", b[2]) if b[0] == "p" and not b[1] else b for b in blocks]
                kind = ""
                if first_text:
                    kind = '<p:ph type="subTitle" idx="1"/>' if slide.cover else '<p:ph %sidx="%d"/>' % ('sz="half" ' if len(cols) > 1 else "", ph)
                    first_text = False
                add(_shape(n[0], "Content %d" % n[0], x, y, w, ph_h, _text_paras(blocks, links, size), kind))
            elif p[0] == "code":
                lines = p[1] or [""]
                size = 1800
                while size > 800 and (len(lines) * size * 127 * 1.25 > ph_h or max(map(display_width, lines)) * size * 127 * 0.62 > w):
                    size -= 100
                body = "".join(_para([(ln or " ", "c", None)], links, '<a:pPr marL="0" indent="0"><a:buNone/></a:pPr>', size) for ln in lines)
                add(_shape(n[0], "Code %d" % n[0], x, y, w, ph_h, body))
            elif p[0] == "table":
                add(_table(n[0], p[1], x, y, w, ph_h, links))
            else:
                data = deck.picture(p[2])
                size = picture_size(data) if data else None
                if not size or not size[0] or not size[1]:
                    add(_shape(n[0], "Picture %d" % n[0], x, y, w, ph_h, _para([("[%s]" % (p[1] or p[2]), "", None)], links,
                                                                            '<a:pPr algn="ctr"/>', 1800), "", "ctr"))
                else:
                    k = min(w / size[0], ph_h / size[1])
                    pw, phh = int(size[0] * k), int(size[1] * k)
                    if p[2] not in used:
                        used.append(p[2])
                    pictures.setdefault(p[2], (data, size[2]))
                    add('<p:pic><p:nvPicPr><p:cNvPr id="%d" name="Picture %d" descr=%s/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>'
                        '<p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdP%d"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>'
                        '<a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
                        % (n[0], n[0], quoteattr(_BAD.sub("", p[1])), used.index(p[2]) + 1, x + (w - pw) // 2, y + (ph_h - phh) // 2, pw, phh))
            y += ph_h + 120000
        ph += 1
    xml = (_HEADER + '<p:sld %s%s><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>'
           '<a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>%s</p:spTree></p:cSld>'
           '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>' % (_NS, ' show="0"' if slide.hidden else "", "".join(shapes)))
    return xml, links, used


def _theme(name):
    bg, text, title, accent = THEMES[name]
    colors = "".join('<a:%s><a:srgbClr val="%s"/></a:%s>' % (k, v, k) for k, v in (
        ("dk1", text), ("lt1", bg), ("dk2", title), ("lt2", bg), ("accent1", accent), ("accent2", title), ("accent3", "4CA66B"),
        ("accent4", "D9822B"), ("accent5", "8B5FBF"), ("accent6", "777777"), ("hlink", accent), ("folHlink", accent)))
    fonts = "".join('<a:%s><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:%s>' % (k, k) for k in ("majorFont", "minorFont"))
    solid = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    ln = '<a:ln w="9525">%s</a:ln>' % solid
    return (_HEADER + '<a:theme xmlns:a="%s" name="Dornix %s"><a:themeElements><a:clrScheme name="%s">%s</a:clrScheme><a:fontScheme name="Dornix">%s</a:fontScheme>'
            '<a:fmtScheme name="Dornix"><a:fillStyleLst>%s</a:fillStyleLst><a:lnStyleLst>%s</a:lnStyleLst><a:effectStyleLst>%s</a:effectStyleLst>'
            '<a:bgFillStyleLst>%s</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>' % (
                _A, name, name, colors, fonts, solid * 3, ln * 3, "<a:effectStyle><a:effectLst/></a:effectStyle>" * 3, solid * 3))


_TREE = ('<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
         '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>')
_MAP = ('<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" '
        'accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>')


def _rels(items):
    return _HEADER + '<Relationships xmlns="%s">%s</Relationships>' % (_REL, "".join(
        '<Relationship Id="%s" Type="%s" Target=%s%s/>' % (i, t if "://" in t else _R + "/" + t, quoteattr(_BAD.sub("", to)),
                                                          ' TargetMode="External"' if t == "hyperlink" else "") for i, t, to in items))


def _master():
    levels = "".join('<a:lvl%dpPr marL="%d" indent="-285750" algn="l"><a:spcBef><a:spcPts val="600"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="•"/>'
                     '<a:defRPr sz="%d"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl%dpPr>'
                     % (i, 285750 * i, max(1400, 2800 - 400 * (i - 1)), i) for i in range(1, 10))
    title = _shape(2, "Title", 700000, 380000, SW - 1400000, 950000, '<a:p><a:r><a:rPr lang="en-US"/><a:t>Title</a:t></a:r></a:p>', '<p:ph type="title"/>', "ctr")
    body = _shape(3, "Text", 700000, 1500000, SW - 1400000, 4800000, '<a:p><a:r><a:rPr lang="en-US"/><a:t>Text</a:t></a:r></a:p>', '<p:ph type="body" idx="1"/>')
    return (_HEADER + '<p:sldMaster %s><p:cSld><p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
            '<p:spTree>%s%s%s</p:spTree></p:cSld>%s<p:sldLayoutIdLst>%s</p:sldLayoutIdLst><p:txStyles><p:titleStyle><a:lvl1pPr algn="l"><a:buNone/>'
            '<a:defRPr sz="3600" b="1"><a:solidFill><a:schemeClr val="tx2"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle>'
            '<p:bodyStyle>%s</p:bodyStyle><p:otherStyle>%s</p:otherStyle></p:txStyles></p:sldMaster>'
            % (_NS, _TREE, title, body, _MAP, "".join('<p:sldLayoutId id="%d" r:id="rId%d"/>' % (2147483649 + i, i + 1) for i in range(3)), levels,
               re.sub(r'<a:buFont.*?/><a:buChar.*?/>', "<a:buNone/>", re.sub(r'marL="\d+" indent="-\d+"', 'marL="0" indent="0"', levels))))


def _layout(kind, name):
    if kind == "title":
        shapes = _shape(2, "Title", 1000000, 1700000, SW - 2000000, 1700000, "", '<p:ph type="ctrTitle"/>', "b") + \
            _shape(3, "Subtitle", 1000000, 3600000, SW - 2000000, 2300000, "", '<p:ph type="subTitle" idx="1"/>')
    else:
        shapes = _shape(2, "Title", 700000, 380000, SW - 1400000, 950000, "", '<p:ph type="title"/>', "ctr")
        if kind == "obj":
            shapes += _shape(3, "Content", 700000, 1500000, SW - 1400000, 4800000, "", '<p:ph idx="1"/>')
        else:
            w = (SW - 1800000) // 2
            shapes += _shape(3, "Content 1", 700000, 1500000, w, 4800000, "", '<p:ph sz="half" idx="1"/>') + \
                _shape(4, "Content 2", 1100000 + w, 1500000, w, 4800000, "", '<p:ph sz="half" idx="2"/>')
    return (_HEADER + '<p:sldLayout %s type="%s" preserve="1"><p:cSld name="%s"><p:spTree>%s%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/>'
            '</p:clrMapOvr></p:sldLayout>' % (_NS, kind, name, _TREE, shapes))


def write_pptx(deck):
    ct = "application/vnd.openxmlformats-officedocument.presentationml.%s+xml"
    types = [("ppt/presentation.xml", ct % "presentation.main"), ("ppt/slideMasters/slideMaster1.xml", ct % "slideMaster"),
             ("ppt/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml"),
             ("docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml"),
             ("docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml")]
    parts = {}
    title = next((s.title for s in deck.slides if s.title), "")
    parts["ppt/theme/theme1.xml"] = _theme(deck.theme)
    parts["ppt/slideMasters/slideMaster1.xml"] = _master()
    parts["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = _rels(
        [("rId%d" % i, "slideLayout", "../slideLayouts/slideLayout%d.xml" % i) for i in (1, 2, 3)] + [("rId4", "theme", "../theme/theme1.xml")])
    for i, (kind, name) in enumerate((("title", "Title Slide"), ("obj", "Title and Content"), ("twoObj", "Two Content")), 1):
        parts["ppt/slideLayouts/slideLayout%d.xml" % i] = _layout(kind, name)
        parts["ppt/slideLayouts/_rels/slideLayout%d.xml.rels" % i] = _rels([("rId1", "slideMaster", "../slideMasters/slideMaster1.xml")])
        types.append(("ppt/slideLayouts/slideLayout%d.xml" % i, ct % "slideLayout"))
    pictures = {}
    notes = [s.notes for s in deck.slides if s.notes.strip()]
    if notes:
        parts["ppt/notesMasters/notesMaster1.xml"] = (
            _HEADER + '<p:notesMaster %s><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree>%s%s'
            '</p:spTree></p:cSld>%s</p:notesMaster>' % (_NS, _TREE, _shape(3, "Notes", 685800, 4400550, 5486400, 3600450, "", '<p:ph type="body" idx="1"/>'), _MAP))
        parts["ppt/notesMasters/_rels/notesMaster1.xml.rels"] = _rels([("rId1", "theme", "../theme/theme2.xml")])
        parts["ppt/theme/theme2.xml"] = _theme("Light")
        types += [("ppt/notesMasters/notesMaster1.xml", ct % "notesMaster"), ("ppt/theme/theme2.xml", types[2][1])]
    for i, s in enumerate(deck.slides, 1):
        xml, links, used = _slide_xml(deck, s, pictures)
        parts["ppt/slides/slide%d.xml" % i] = xml
        types.append(("ppt/slides/slide%d.xml" % i, ct % "slide"))
        layout = 1 if s.cover else 3 if len(s.columns()) > 1 else 2
        rels = [("rId1", "slideLayout", "../slideLayouts/slideLayout%d.xml" % layout)] + [(rid, "hyperlink", u) for u, rid in links.items()]
        order = list(pictures)
        rels += [("rIdP%d" % (k + 1), "image", "../media/image%d.%s" % (order.index(nm) + 1, pictures[nm][1])) for k, nm in enumerate(used)]
        if s.notes.strip():
            body = "".join('<a:p><a:r><a:rPr lang="en-US"/><a:t>%s</a:t></a:r></a:p>' % _x(ln) if ln else "<a:p/>" for ln in s.notes.split("\n"))
            parts["ppt/notesSlides/notesSlide%d.xml" % i] = (
                _HEADER + '<p:notes %s><p:cSld><p:spTree>%s<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>'
                '<p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>%s</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr>'
                '<a:masterClrMapping/></p:clrMapOvr></p:notes>' % (_NS, _TREE, body))
            parts["ppt/notesSlides/_rels/notesSlide%d.xml.rels" % i] = _rels(
                [("rId1", "notesMaster", "../notesMasters/notesMaster1.xml"), ("rId2", "slide", "../slides/slide%d.xml" % i)])
            types.append(("ppt/notesSlides/notesSlide%d.xml" % i, ct % "notesSlide"))
            rels.append(("rIdN", "notesSlide", "../notesSlides/notesSlide%d.xml" % i))
        parts["ppt/slides/_rels/slide%d.xml.rels" % i] = _rels(rels)
    for i, (data, ext) in enumerate(pictures.values(), 1):
        parts["ppt/media/image%d.%s" % (i, ext)] = data
    n = len(deck.slides)
    parts["ppt/presentation.xml"] = (
        _HEADER + '<p:presentation %s><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdM"/></p:sldMasterIdLst>%s<p:sldIdLst>%s</p:sldIdLst>'
        '<p:sldSz cx="%d" cy="%d"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>' % (
            _NS, '<p:notesMasterIdLst><p:notesMasterId r:id="rIdN"/></p:notesMasterIdLst>' if notes else "",
            "".join('<p:sldId id="%d" r:id="rId%d"/>' % (255 + i, i) for i in range(1, n + 1)), SW, SH))
    parts["ppt/_rels/presentation.xml.rels"] = _rels(
        [("rId%d" % i, "slide", "slides/slide%d.xml" % i) for i in range(1, n + 1)] + [("rIdM", "slideMaster", "slideMasters/slideMaster1.xml"),
                                                                                      ("rIdT", "theme", "theme/theme1.xml")] +
        ([("rIdN", "notesMaster", "notesMasters/notesMaster1.xml")] if notes else []))
    parts["_rels/.rels"] = _rels([("rId1", "officeDocument", "ppt/presentation.xml"), ("rId2", "extended-properties", "docProps/app.xml"),
                                  ("rId3", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml")])
    parts["docProps/app.xml"] = _HEADER + ('<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
                                           '<Application>Dornix Office</Application><Slides>%d</Slides></Properties>' % n)
    parts["docProps/core.xml"] = _HEADER + (
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">'
        '<dc:title>%s</dc:title></cp:coreProperties>' % _x(plain(markup.parse_inline(title))))
    parts["[Content_Types].xml"] = _HEADER + (
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" '
        'ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>%s%s</Types>' % (
            "".join('<Default Extension="%s" ContentType="image/%s"/>' % (e, e) for e in ("png", "jpeg", "gif")),
            "".join('<Override PartName="/%s" ContentType="%s"/>' % t for t in types)))
    ordered = {"[Content_Types].xml": parts.pop("[Content_Types].xml")}
    ordered.update(parts)
    return _zip(ordered)


# ================================================================ PPTX: reading
def _a(tag):
    return "{%s}%s" % (_A, tag)


def _p(tag):
    return "{%s}%s" % (_P, tag)


def _target(base, to):
    if to.startswith("/"):
        return to[1:]
    return os.path.normpath(os.path.join(os.path.dirname(base), to)).replace(os.sep, "/")


def _read_rels(z, part):
    folder, name = os.path.split(part)
    root = read_xml(z, "%s/_rels/%s.rels" % (folder, name))
    out = {}
    for r in root if root is not None else ():
        to = r.get("Target") or ""
        out[r.get("Id")] = (r.get("Type", "").rpartition("/")[2], to if r.get("TargetMode") == "External" else _target(part, to))
    return out


def _spans_in(p, rels):
    out = []
    for r in p:
        tag = r.tag.rpartition("}")[2]
        if tag == "br":
            out.append(("\n", "", None))
        elif tag in ("r", "fld"):
            t = r.find(_a("t"))
            pr = r.find(_a("rPr"))
            marks, link = "", None
            if pr is not None:
                marks = ("b" if pr.get("b") in ("1", "true") else "") + ("i" if pr.get("i") in ("1", "true") else "") + \
                    ("u" if pr.get("u", "none") != "none" else "") + ("s" if pr.get("strike", "noStrike") != "noStrike" else "")
                f = pr.find(_a("latin"))
                if f is not None and re.match(r"(Courier|Consolas|.*Mono)", f.get("typeface") or ""):
                    marks += "c"
                h = pr.find(_a("hlinkClick"))
                if h is not None:
                    link = rels.get(h.get("{%s}id" % _R), (None, None))[1]
                    marks = marks.replace("u", "")
            if t is not None and t.text:
                out.append((t.text.replace("\x0b", "\n"), marks, link))
    return _join(out)


def _blocks_in(body, rels, bullets):
    """Paragraphs of a shape as blocks. bullets: is a paragraph a list item if nothing else is said?"""
    blocks, count = [], {}
    style = body.find(_a("lstStyle"))
    for p in body.findall(_a("p")):
        spans = _spans_in(p, rels)
        if not plain(spans).strip():
            count = {}
            continue
        pr = p.find(_a("pPr"))
        d = int(pr.get("lvl", 0)) if pr is not None and pr.get("lvl", "0").isdigit() else 0
        num = None
        item = bullets
        for src in (style.find(_a("lvl%dpPr" % (d + 1))) if style is not None else None, pr):
            if src is None:
                continue
            if src.find(_a("buNone")) is not None:
                item, num = False, None
            elif src.find(_a("buChar")) is not None or src.find(_a("buBlip")) is not None:
                item, num = True, None
            elif src.find(_a("buAutoNum")) is not None:
                item, num = True, src.find(_a("buAutoNum"))
        if all("c" in m for _t, m, _k in spans) and not item:
            line = plain(spans)
            if blocks and blocks[-1][0] == "code":
                blocks[-1][1].append(line.rstrip() if line.strip() else "")
            else:
                blocks.append(("code", [line.rstrip()]))
            continue
        if not item:
            algn = pr.get("algn") if pr is not None else None
            blocks.append(("p", {"r": "r"}.get(algn, ""), spans))
            count = {}
            continue
        n = None
        if num is not None:
            start = int(num.get("startAt", "1")) if num.get("startAt", "1").isdigit() else 1
            n = count[d] + 1 if d in count and start <= count[d] + 1 else start
            count[d] = n
        count = {k: v for k, v in count.items() if k <= d}
        blocks.append(("li", d, n, spans))
    markup._tidy_depths(blocks)
    return blocks


def _slide_text(blocks):
    """Blocks as Markdown; lines of plain text stay together."""
    out = []
    for b in blocks:
        t = markup.show([b])
        if out and b[0] == "p" and out[-1][0] == "p" and not b[1]:
            out[-1] = ("p", out[-1][1] + "\n" + t.replace("  \n", "\n"))
        elif out and b[0] == "li" and out[-1][0] == "li":
            out[-1] = ("li", out[-1][1] + "\n" + t)
        else:
            out.append((b[0], t.replace("  \n", "\n") if b[0] == "p" else t))
    return "\n\n".join(t for _k, t in out)


def read_pptx(z, names):
    """(slides, media, name of the theme, was it written by us)"""
    top = read_xml(z, "ppt/presentation.xml")
    rels = _read_rels(z, "ppt/presentation.xml")
    app = read_xml(z, "docProps/app.xml")
    own = app is not None and any((el.text or "") == "Dornix Office" for el in app)
    theme = ""
    for kind, to in rels.values():
        if kind == "theme" and own:
            root = read_xml(z, to)
            theme = (root.get("name") or "").replace("Dornix ", "") if root is not None else ""
    slides, media = [], {}
    ids = top.find(_p("sldIdLst"))
    for el in ids if ids is not None else ():
        part = rels.get(el.get("{%s}id" % _R), (None, None))[1]
        root = read_xml(z, part) if part else None
        if root is not None:
            slides.append(_read_slide(z, part, root, media, own))
    return tuple(slides), media, theme, own


def title_from(found):
    """The title of a slide where it is an ordinary text: one short line above all others. It is taken out."""
    if len(found) < 2:
        return ""
    top = min(found, key=lambda f: f[0][1])
    text = top[1].strip()
    m = re.match(r"-> (.*) <-$|(.*) ->$", text)
    line = (m.group(1) or m.group(2)) if m else text
    if "\n" in text or len(line) > 90 or re.match(r"[-*+>#|!`]|\d+[.)] |->", line) or any(f[0][1] == top[0][1] for f in found if f is not top):
        return ""
    found.remove(top)
    return line


def arrange(found, width, cover, two, near, in_order=False):
    """The text of a slide from its parts [((x, y), text)]: from top to bottom, in one or two columns."""
    left = [f for f in found if f[0][0] < width * 0.42]
    right = [f for f in found if f[0][0] >= width * 0.42]
    if left and right and not cover and (two or any(abs(a[0][1] - b[0][1]) < near for a in left for b in right)):
        return "\n\n".join(t for _p0, t in left) + "\n\n" + COLUMNS + "\n\n" + "\n\n".join(t for _p0, t in right)
    return "\n\n".join(t for _p0, t in (found if in_order else sorted(found, key=lambda f: f[0][1])))


def _read_slide(z, part, root, media, own):
    rels = _read_rels(z, part)
    title, cover, found, notes = "", False, [], ""
    layout = next((to for k, to in rels.values() if k == "slideLayout"), None)
    lay = read_xml(z, layout) if layout else None
    places = {}         # where the layout puts what the slide does not place itself
    for sp in lay.iter(_p("sp")) if lay is not None else ():
        ph, off = sp.find(".//" + _p("ph")), sp.find(".//" + _a("off"))
        if ph is not None and off is not None:
            places[ph.get("idx", "0")] = int(off.get("x", 0)), int(off.get("y", 0))

    def place(el, ph=None):
        off = el.find(".//" + _a("off"))
        if off is not None:
            try:
                return int(float(off.get("x", 0))), int(float(off.get("y", 0)))
            except ValueError:
                pass
        return places.get(ph.get("idx", "0"), (0, 0)) if ph is not None else (0, 0)

    def walk(tree):
        nonlocal title, cover
        for el in tree:
            tag = el.tag.rpartition("}")[2]
            if tag == "grpSp":
                walk(el)
            elif tag == "AlternateContent":     # a new kind of thing and how old programs should show it
                walk(el[-1] if len(el) else ())
            elif tag == "sp":
                body = el.find(_p("txBody"))
                if body is None:
                    continue
                ph = el.find(_p("nvSpPr") + "/" + _p("nvPr") + "/" + _p("ph"))
                kind = ph.get("type", "obj") if ph is not None else None
                if kind in ("dt", "ftr", "sldNum", "hdr"):
                    continue
                if kind in ("title", "ctrTitle") and not title:
                    spans = []
                    for p in body.findall(_a("p")):
                        spans += ([(" ", "", None)] if spans else []) + _spans_in(p, rels)
                    if all("b" in m for t, m, _k in spans if t.strip()):       # titles are bold anyway
                        spans = [(t, m.replace("b", ""), k) for t, m, k in spans]
                    title = markup._spans_text(spans).replace("\n", " ").strip()
                    cover = kind == "ctrTitle"
                    continue
                blocks = _blocks_in(body, rels, kind in ("body", "obj"))
                if kind == "subTitle":
                    blocks = [("p", "", b[2]) if b[0] == "p" else b for b in blocks]
                if blocks:
                    found.append((place(el, ph), _slide_text(blocks)))
            elif tag == "graphicFrame":
                tbl = el.find(".//" + _a("tbl"))
                if tbl is None:
                    text = _drawn(z, el, rels)
                    if text:
                        found.append((_frame_place(el), text))
                    continue
                rows, align = [], []
                for tr in tbl.findall(_a("tr")):
                    row = []
                    for tc in tr.findall(_a("tc")):
                        cell = []
                        for p in tc.iter(_a("p")):
                            cell += ([("\n", "", None)] if cell else []) + _spans_in(p, rels)
                            if len(row) >= len(align):
                                pr = p.find(_a("pPr"))
                                align.append({"ctr": "c", "r": "r"}.get(pr.get("algn") if pr is not None else None, ""))
                        row.append(cell if rows else [(t, m.replace("b", ""), k) for t, m, k in cell])
                    rows.append(row)
                if rows:
                    n = max(map(len, rows))
                    rows = [r + [[]] * (n - len(r)) for r in rows]
                    found.append((_frame_place(el), markup.show([("table", rows, (align + [""] * n)[:n])])))
            elif tag == "pic":
                blip = el.find(".//" + _a("blip"))
                to = rels.get(blip.get("{%s}embed" % _R), (None, None))[1] if blip is not None else None
                try:
                    data = z.read(to) if to and z.getinfo(to).file_size < 50 << 20 else None
                except KeyError:
                    data = None
                if data and picture_size(data):
                    name = os.path.basename(to)
                    media[name] = data
                    pr = el.find(_p("nvPicPr") + "/" + _p("cNvPr"))
                    alt = re.sub(r"[\[\]\n]", " ", pr.get("descr") or "") if pr is not None else ""
                    found.append((place(el), "![%s](%s)" % (alt.strip(), name)))
    tree = root.find(_p("cSld") + "/" + _p("spTree"))
    walk(tree if tree is not None else ())
    if not title and not own:
        title = title_from(found)
    body = arrange(found, SW, cover, lay is not None and lay.get("type") == "twoObj", 900000, own)
    for kind, to in rels.values():
        if kind == "notesSlide":
            nroot = read_xml(z, to)
            for sp in nroot.iter(_p("sp")) if nroot is not None else ():
                ph = sp.find(".//" + _p("ph"))
                body_ = sp.find(_p("txBody"))
                if ph is not None and ph.get("type") == "body" and body_ is not None:
                    notes = "\n".join(plain(_spans_in(p, {})) for p in body_.findall(_a("p"))).strip("\n")
    return Slide(title=title, body=body, notes=notes, cover=cover, hidden=root.get("show") in ("0", "false"))


def _drawn(z, el, rels):
    """A chart as a table of its numbers, SmartArt as a list."""
    for x in el.iter():
        tag = x.tag.rpartition("}")[2]
        if tag == "chart":
            root = read_xml(z, rels.get(x.get("{%s}id" % _R), (None, ""))[1] or "")
            return _chart_table(root) if root is not None else ""
        if tag == "relIds":
            root = read_xml(z, rels.get(x.get("{%s}dm" % _R), (None, ""))[1] or "")
            out = []
            for pt in root.iter() if root is not None else ():
                if pt.tag.endswith("}pt") and pt.get("type", "node") in ("node", "asst"):
                    t = " ".join("".join(r.text or "" for r in p.iter(_a("t"))) for p in pt.iter(_a("p"))).strip()
                    if t:
                        out.append(("li", 0, None, [(t, "", None)]))
            return markup.show(out) if out else ""
    return ""


def _chart_table(root):
    c = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"

    def points(el):
        out = {}
        for pt in el.iter(c + "pt") if el is not None else ():
            v = pt.find(c + "v")
            if (pt.get("idx") or "").isdigit() and int(pt.get("idx")) < 1000:
                t = v.text or "" if v is not None else ""
                try:
                    t = "%g" % round(float(t), 6) if re.search(r"\d\.\d{6}|[eE]", t) else t
                except ValueError:
                    pass
                out.setdefault(int(pt.get("idx")), t)
        return out
    series = [(points(s.find(c + "tx")).get(0, ""), points(s.find(c + "cat") if s.find(c + "cat") is not None else s.find(c + "xVal")),
               points(s.find(c + "val") if s.find(c + "val") is not None else s.find(c + "yVal"))) for s in root.iter(c + "ser")]
    title = root.find("%schart/%stitle" % (c, c))
    title = "".join(t.text or "" for t in title.iter(_a("t"))).strip() if title is not None else ""
    n = max((max(v, default=-1) for _t, _k, v in series), default=-1) + 1
    if not n:
        return markup.show([("p", "", [(title, "b", None)])]) if title else ""
    names = next((k for _t, k, _v in series if k), {})
    rows = [[""] + [t for t, _k, _v in series]] + [[names.get(i, str(i + 1))] + [v.get(i, "") for _t, _k, v in series] for i in range(n)]
    out = [("table", [[[(x, "", None)] if x else [] for x in row] for row in rows], [""] + ["r"] * len(series))]
    return markup.show(([("p", "", [(title, "b", None)])] if title else []) + out)


def _frame_place(el):
    off = el.find(_p("xfrm") + "/" + _a("off"))
    return (int(off.get("x", 0)), int(off.get("y", 0))) if off is not None else (0, 0)


# ================================================================ ODP: reading
def read_odp(z):
    root = read_xml(z, "content.xml")
    draw = "{urn:oasis:names:tc:opendocument:xmlns:drawing:1.0}"
    pres = "{urn:oasis:names:tc:opendocument:xmlns:presentation:1.0}"
    slides, media = [], {}

    def text_of(p):
        out = []

        def walk(e):
            out.append(e.text or "")
            for c in e:
                tag = c.tag.rpartition("}")[2]
                out.append({"s": " ", "tab": " ", "line-break": "\n"}.get(tag, ""))
                walk(c)
                out.append(c.tail or "")
        walk(p)
        return re.sub(r"[ \t\r]+", " ", "".join(out)).strip()

    def lines(el, depth=-1):
        out = []
        for c in el:
            tag = c.tag.rpartition("}")[2]
            if tag in ("p", "h"):
                t = text_of(c)
                if t:
                    if depth < 0 and out and re.match(r"\s*- ", out[-1]):
                        out.append("")
                    out.append(("   " * depth + "- " if depth >= 0 else "") + t)
            elif tag in ("list", "list-item", "text-box"):
                out += lines(c, depth + (tag == "list"))
        return out
    for page in root.iter(draw + "page"):
        title, body, notes, cover = "", [], "", False
        for el in page:
            if el.tag.endswith("}notes"):
                notes = "\n".join(ln for box in el.iter(draw + "text-box") for ln in lines(box))
                continue
            kind = el.get(pres + "class")
            if kind == "title":
                title = " ".join(lines(el))
                continue
            cover = cover or kind == "subtitle"
            table = next(el.iter(_q("table:table")), None)
            image = el.find(draw + "image")
            if table is not None:
                rows = [[[(" ".join(text_of(p) for p in cell.iter(_q("text:p"))), "", None)] for cell in tr if cell.tag.endswith("}table-cell")]
                        for tr in table.iter(_q("table:table-row"))]
                n = max(map(len, rows), default=0)
                if n:
                    body.append(markup.show([("table", [r + [[]] * (n - len(r)) for r in rows], [""] * n)]))
            elif image is not None:
                name = image.get(_q("xlink:href")) or ""
                try:
                    data = z.read(name)
                except KeyError:
                    continue
                if picture_size(data):
                    media[os.path.basename(name)] = data
                    body.append("![](%s)" % os.path.basename(name))
            else:
                t = [ln for box in el.iter(draw + "text-box") for ln in lines(box)]
                if t:
                    body.append("\n".join(t))
        slides.append(Slide(title=title, body="\n\n".join(body), notes=notes, cover=cover))
    return tuple(slides), media


# ================================================================ HTML
def to_html(deck):
    """One file that shows itself in any browser: arrows, F - full screen."""
    import base64
    bg, text, title, accent = THEMES[deck.theme]
    out = []
    for s in deck.slides:
        if s.hidden:
            continue
        cols = []
        for part in s.columns():
            body = []
            for c in chunks(part):
                if c[0] == "text":
                    body.append(re.search(r"<body>\n(.*)\n</body>", markup.to_html(c[1]), re.S).group(1))
                elif c[0] in ("code", "table"):
                    block = ("code", c[1]) if c[0] == "code" else c[1]
                    body.append(re.search(r"<body>\n(.*)\n</body>", markup.to_html([block]), re.S).group(1))
                else:
                    data = deck.picture(c[2])
                    size = picture_size(data) if data else None
                    body.append('<img alt=%s src="data:image/%s;base64,%s">' % (quoteattr(c[1]), size[2], base64.b64encode(data).decode())
                                if size else "<p>[%s]</p>" % html.escape(c[1] or c[2]))
            cols.append("<div>%s</div>" % "\n".join(body))
        out.append('<section%s><h1>%s</h1><div class="cols">%s</div></section>' % (
            ' class="cover"' if s.cover else "", markup._spans_html(markup.parse_inline(s.title)), "".join(cols)))
    name = next((plain(markup.parse_inline(s.title)) for s in deck.slides if s.title), deck.name)
    return ("<!DOCTYPE html>\n<html><head><meta charset=\"utf-8\"><title>%s</title><style>html,body{margin:0;height:100%%;background:#%s;color:#%s;"
            "font-family:Calibri,Arial,sans-serif}section{display:none;box-sizing:border-box;height:100vh;padding:6vh 7vw;font-size:3.2vh;line-height:1.35;"
            "overflow:auto}section.on{display:block}h1{color:#%s;font-size:6vh;margin:0 0 4vh}.cover{text-align:center;padding-top:28vh}.cover h1{font-size:8vh}"
            ".cols{display:flex;gap:4vw}.cols>div{flex:1;min-width:0}img{max-width:100%%;max-height:65vh}table{border-collapse:collapse}td,th{border:1px solid;padding:.3em .7em;"
            "text-align:left}th{background:#%s;color:#%s}pre{font-size:.85em}a{color:#%s}li{margin:.3em 0}#n{position:fixed;right:2vw;bottom:2vh;opacity:.6}"
            "@media print{section{display:block;page-break-after:always}#n{display:none}}</style></head><body>\n%s\n<div id=\"n\"></div><script>"
            "var s=document.querySelectorAll('section'),i=(parseInt(location.hash.slice(1))||1)-1;function go(k){i=Math.max(0,Math.min(s.length-1,k));"
            "s.forEach(function(e,j){e.className=e.className.replace(/ ?on/,'')+(j==i?' on':'')});location.hash=i+1;document.getElementById('n').textContent=(i+1)+' / '+s.length}"
            "document.onkeydown=function(e){var k=e.key;if(k=='ArrowRight'||k==' '||k=='PageDown')go(i+1);else if(k=='ArrowLeft'||k=='PageUp')go(i-1);"
            "else if(k=='Home')go(0);else if(k=='End')go(s.length-1);else if(k=='f'||k=='F'||k=='а')document.documentElement.requestFullscreen()};"
            "document.onclick=function(e){if(e.target.tagName!='A')go(i+1)};go(i)</script></body></html>\n"
            % (html.escape(name), bg, text, title, accent, bg, accent, "\n".join(out)))
