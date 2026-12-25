"""Presentations of PowerPoint 97-2003 (.ppt, .pps, .pot)."""

import re

from ded.i18n import _

from . import deck, markup, oldfile
from .base import FormatError
from .oldfile import u16, u32

_TITLES, _BODIES = (0, 6), (1, 5, 7, 8)     # kinds of texts


def _records(d, i=0, end=None):
    """(type, instance, start of the content, its end)"""
    end = len(d) if end is None else min(end, len(d))
    while i + 8 <= end:
        head, kind, size = u16(d, i), u16(d, i + 2), u32(d, i + 4)
        i += 8
        stop = min(i + size, end)
        yield kind, head >> 4, i, stop
        i = stop


def _find(d, kind, i, end, deep=()):
    """The first record of a kind; deep: containers to look into."""
    for k, inst, a, b in _records(d, i, end):
        if k == kind:
            return inst, a, b
        if k in deep:
            got = _find(d, kind, a, b, deep)
            if got:
                return got
    return None


class _Reader:
    def __init__(self, data):
        parts = oldfile.streams(data)
        self.d = d = parts.get("powerpoint document") or b""
        self.pictures = parts.get("pictures", b"")
        user = parts.get("current user", b"")
        self.places = {}                    # number of an object: where it is
        doc = None
        seen = set()
        at = u32(user, 16) if len(user) >= 20 else 0
        if not (at + 36 <= len(d) and u16(d, at + 2) == 0x0FF5):        # look for the last one
            found = [i for i, k in ((m.start() - 2, 0) for m in re.finditer(b"\xf5\x0f\x1c\0\0\0|\xf5\x0f\x20\0\0\0", d)) if i >= 0]
            at = found[-1] if found else 0
        while at and at not in seen and at + 36 <= len(d) and u16(d, at + 2) == 0x0FF5:
            seen.add(at)
            before, table, ref = u32(d, at + 16), u32(d, at + 20), u32(d, at + 24)
            doc = ref if doc is None else doc
            if table + 8 <= len(d) and u16(d, table + 2) in (0x1772, 0x1771):
                i, end = table + 8, min(len(d), table + 8 + u32(d, table + 4))
                while i + 4 <= end:
                    v = u32(d, i)
                    i += 4
                    for k in range(v >> 20):
                        if i + 4 <= end:
                            self.places.setdefault((v & 0xFFFFF) + k, u32(d, i))
                        i += 4
            at = before
        self.doc = self._object(doc, 0x03E8)
        if self.doc is None:
            self.doc = next(((a, b) for k, _i, a, b in _records(d) if k == 0x03E8), None)
        if self.doc is None:
            raise FormatError(_("The file is damaged or is not a presentation"))
        self.width = 5760
        got = _find(d, 0x03E9, *self.doc)
        if got and got[2] - got[1] >= 8:
            self.width = max(1, u32(d, got[1]))
        self.links = self._links()
        self.blips = self._blips()
        self.media = {}

    def _object(self, number, kind):
        at = self.places.get(number)
        if at is None or at + 8 > len(self.d) or u16(self.d, at + 2) != kind:
            return None
        return at + 8, min(len(self.d), at + 8 + u32(self.d, at + 4))

    def _links(self):
        out, d = {}, self.d
        box = _find(d, 0x0409, *self.doc)
        for kind, _i, a, b in _records(d, box[1], box[2]) if box else ():
            if kind != 0x0FD7:
                continue
            number, texts = None, {}
            for k, inst, x, y in _records(d, a, b):
                if k == 0x0FD3 and y - x >= 4:
                    number = u32(d, x)
                elif k == 0x0FBA:
                    texts[inst] = d[x:y].decode("utf-16-le", "replace")
            url = texts.get(1) or ""
            if number is not None and re.match(r"(https?|mailto|ftp):", url):
                out[number] = url
        return out

    def _blips(self):
        """[(where the picture is in its stream)] by number"""
        d = self.d
        group = _find(d, 0x040B, *self.doc)
        store = _find(d, 0xF001, group[1], group[2], (0xF000,)) if group else None
        out = []
        for kind, _i, a, b in _records(d, store[1], store[2]) if store else ():
            out.append(u32(d, a + 28) if kind == 0xF007 and b - a >= 36 else None)
        return out

    def _picture(self, number):
        """The name of a picture in the presentation, or None if its kind cannot be used."""
        if not 1 <= number <= len(self.blips) or self.blips[number - 1] is None:
            return None
        at, p = self.blips[number - 1], self.pictures
        if at + 8 > len(p):
            return None
        head, kind, size = u16(p, at), u16(p, at + 2), u32(p, at + 4)
        inst = head >> 4
        body = p[at + 8:at + 8 + size]
        if kind in (0xF01D, 0xF02A):
            ext, skip = "jpg", 33 if inst & 1 else 17
        elif kind == 0xF01E:
            ext, skip = "png", 33 if inst & 1 else 17
        else:
            return None
        body = body[skip:]
        if not deck.picture_size(body):
            return None
        name = "picture%d.%s" % (number, ext)
        self.media[name] = body
        return name

    # ------------------------------------------------------------ texts
    def _texts(self, i, end):
        """[(kind, characters, where the styles are, links)]"""
        d, out = self.d, []
        link = None
        for k, _inst, a, b in _records(d, i, end):
            if k == 0x0F9F:
                out.append([u32(d, a) if b - a >= 4 else 4, "", None, []])
            elif not out:
                continue
            elif k == 0x0FA0:
                out[-1][1] = d[a:b].decode("utf-16-le", "replace")
            elif k == 0x0FA8:
                out[-1][1] = d[a:b].decode("latin-1")
            elif k == 0x0FA1:
                out[-1][2] = a, b
            elif k == 0x0FF2:
                atom = _find(d, 0x0FF3, a, b)
                link = self.links.get(u32(d, atom[1] + 4)) if atom and atom[2] - atom[1] >= 8 else None
            elif k == 0x0FDF and b - a >= 8:
                if link:
                    out[-1][3].append((u32(d, a), u32(d, a + 4), link))
                link = None
        return out

    def _runs(self, text, where):
        """([(length, level, bullet or None, align)], [(length, marks)])"""
        d, paras, chars = self.d, [], []
        if where is None:
            return paras, chars
        i, end = where
        total = len(text) + 1
        n = 0
        while n < total and i + 10 <= end:
            count, level, mask = u32(d, i), u16(d, i + 4), u32(d, i + 6)
            i += 10
            bullet = align = None
            if mask & 0xF:
                if mask & 1 and i + 2 <= end:
                    bullet = bool(u16(d, i) & 1)
                i += 2
            for bit, size in ((7, 2), (4, 2), (6, 2), (5, 4), (11, 2), (12, 2), (13, 2), (14, 2), (8, 2), (10, 2), (15, 2)):
                if mask >> bit & 1:
                    if bit == 11 and i + 2 <= end:
                        align = u16(d, i)
                    i += size
            if mask >> 20 & 1 and i + 2 <= end:
                i += 2 + 4 * u16(d, i)
            i += 2 * ((mask >> 16 & 1) + bool(mask & 0xE0000) + (mask >> 21 & 1))
            paras.append((count, min(level, 4), bullet, {1: "c", 2: "r"}.get(align, "")))
            n += max(1, count)
        n = 0
        while n < total and i + 8 <= end:
            count, mask = u32(d, i), u32(d, i + 4)
            i += 8
            marks = ""
            if mask & 0xFFFF and i + 2 <= end:
                flags = u16(d, i)
                marks = "".join(m for m, bit in (("b", 0), ("i", 1), ("u", 2)) if mask >> bit & 1 and flags >> bit & 1)
                i += 2
            i += sum(size for bit, size in ((16, 2), (21, 2), (22, 2), (23, 2), (17, 2), (18, 4), (19, 2)) if mask >> bit & 1)
            chars.append((count, marks))
            n += max(1, count)
        return paras, chars

    def _blocks(self, text, plain_points=False):
        """Blocks of markup.py of one text."""
        kind, chars, where, links = text
        paras, runs = self._runs(chars, where)
        marks, own = [], []
        for count, m in runs:
            marks += [m] * min(count, len(chars) + 1 - len(marks))
        for item in paras:
            own += [item] * min(item[0], len(chars) + 1 - len(own))
        address = {}
        for a, b, url in links:
            address.update((i, url) for i in range(a, min(b, len(chars))))
        out, i = [], 0
        for line in chars.split("\r"):
            _n, level, bullet, align = own[i] if i < len(own) else (0, 0, None, "")
            spans = []
            for k, ch in enumerate(line, i):
                ch = "\n" if ch == "\x0b" else ch if ch >= " " or ch == "\t" else ""
                look = marks[k] if k < len(marks) else "", address.get(k)
                if look[1]:
                    look = look[0].replace("u", ""), look[1]
                if spans and (spans[-1][1], spans[-1][2]) == look:
                    spans[-1] = (spans[-1][0] + ch,) + look
                else:
                    spans.append((ch,) + look)
            i += len(line) + 1
            if "".join(s[0] for s in spans).strip():
                if bullet is None:
                    bullet = kind in _BODIES and not plain_points
                out.append(("li", level, None, spans) if bullet else ("p", align, spans))
        markup._tidy_depths(out)
        return out

    # ------------------------------------------------------------ a slide
    def _shapes(self, i, end, outline, found, title, inside=None):
        d = self.d
        for k, _inst, a, b in _records(d, i, end):
            if k == 0xF003:
                first = _find(d, 0xF004, a, b)
                option = _find(d, 0xF122, first[1], first[2]) if first else None
                place = self._place(first[1], first[2]) if first else None
                if option and any(u16(d, x) & 0x3FFF == 0x39F for x in range(option[1], min(option[2], option[1] + 6 * option[0]) - 5, 6)):
                    self._table(a, b, found, place or inside)
                else:
                    self._shapes(a, b, outline, found, title, place or inside)
            elif k == 0xF004:
                self._shape(a, b, outline, found, title, inside)
            elif k in (0xF002, 0x040C):
                self._shapes(a, b, outline, found, title, inside)

    def _place(self, a, b):
        got = _find(self.d, 0xF010, a, b)
        if got and got[2] - got[1] >= 16:
            y, x = u32(self.d, got[1]), u32(self.d, got[1] + 4)
        elif got and got[2] - got[1] >= 8:
            y, x = u16(self.d, got[1]), u16(self.d, got[1] + 2)
            y, x = y - (y >> 15 << 16), x - (x >> 15 << 16)
        else:
            return None
        return x, y

    def _shape(self, a, b, outline, found, title, inside):
        d = self.d
        about = _find(d, 0xF00A, a, b)
        if about and about[2] - about[1] >= 8 and u32(d, about[1] + 4) & 0x40D:     # a group, deleted, a background
            return
        place = self._place(a, b) or inside or (0, 0)
        data = _find(d, 0xF011, a, b)
        holder = _find(d, 0x0BC3, data[1], data[2]) if data else None
        holder = d[holder[1] + 4] if holder and holder[2] - holder[1] >= 5 else 0
        if holder in (7, 8, 9, 10):         # the date, the number, the footer
            return
        box = _find(d, 0xF00D, a, b)
        texts = []
        if box:
            ref = _find(d, 0x0F9E, box[1], box[2])
            if ref and ref[2] - ref[1] >= 4:
                n = u32(d, ref[1])
                if n < len(outline):
                    texts = [outline[n]]
                    found.append((None, n))
            else:
                texts = self._texts(box[1], box[2])
        for t in texts:
            if t[0] in _TITLES and not title:
                title.append(self._title(t))
                title.append(t[0] == 6)
                continue
            blocks = self._blocks(t, holder in (4, 16))
            if blocks:
                found.append((place, deck._slide_text(blocks)))
        if texts:
            return
        look = _find(d, 0xF00B, a, b)
        if look:
            for x in range(look[1], min(look[2], look[1] + 6 * look[0]) - 5, 6):
                if u16(d, x) & 0x3FFF == 260:
                    name = self._picture(u32(d, x + 2))
                    if name:
                        found.append((place, "![](%s)" % name))

    def _title(self, text):
        spans = []
        for b in self._blocks(text):
            spans += ([(" ", "", None)] if spans else []) + [(t.replace("\n", " "), "", None) for t, _m, _k in b[-1]]
        return markup._spans_text(spans).strip()

    def _table(self, i, end, found, place):
        d, cells = self.d, []
        for k, _inst, a, b in _records(d, i, end):
            at, box = (_find(d, 0xF00F, a, b), _find(d, 0xF00D, a, b)) if k == 0xF004 else (None, None)
            if at is None or box is None or at[2] - at[1] < 16:
                continue
            spans = []
            align = ""
            for t in self._texts(box[1], box[2]):
                for block in self._blocks(t):
                    spans += ([("\n", "", None)] if spans else []) + block[-1]
                    align = block[1] if block[0] == "p" else ""
            x, y = u32(d, at[1]), u32(d, at[1] + 4)
            cells.append((y, x, spans, align))
        rows, cols = sorted({c[0] for c in cells}), sorted({c[1] for c in cells})
        if not rows or len(rows) * len(cols) > 20000:
            return
        grid = [[[] for _c in cols] for _r in rows]
        aligns = [""] * len(cols)
        for y, x, spans, align in cells:
            r, c = rows.index(y), cols.index(x)
            grid[r][c] = spans if r else [(t, m.replace("b", ""), k) for t, m, k in spans]
            aligns[c] = align or aligns[c]
        if any(c for r in grid for c in r):
            found.append((place or (0, 0), markup.show([("table", grid, aligns)])))

    def slides(self):
        d = self.d
        lists = {}
        for kind, inst, a, b in _records(d, *self.doc):
            if kind == 0x0FF0:
                lists[inst] = a, b
        notes = {}
        for ref, number, _t in self._listed(lists.get(2)):
            notes[number] = ref
        out = []
        listed = self._listed(lists.get(0))
        for ref, _number, outline in listed:
            where = self._object(ref, 0x03EE)
            if where is not None:
                out.append(self._slide(where, outline, notes))
        if not listed and not self.places:
            out = [self._slide((a, b), [], notes) for k, _i, a, b in _records(d) if k == 0x03EE]
        return tuple(out), self.media

    def _listed(self, where):
        """[(object, number of the slide, its texts in the outline)]"""
        out, d, start = [], self.d, None
        if where is None:
            return out
        for k, _i, a, b in _records(d, *where):
            if k == 0x03F3 and b - a >= 16:
                if out:
                    out[-1][2].extend(self._texts(start, a - 8))
                out.append((u32(d, a), u32(d, a + 12), []))
                start = b
        if out:
            out[-1][2].extend(self._texts(start, where[1]))
        return out

    def _slide(self, where, outline, notes):
        d = self.d
        found, title = [], []
        about = _find(d, 0x03EF, *where)
        geometry, note = -1, 0
        if about and about[2] - about[1] >= 20:
            geometry, note = u32(d, about[1]), u32(d, about[1] + 16)
        self._shapes(where[0], where[1], outline, found, title)
        used = {n for p, n in found if p is None}
        found = [f for f in found if f[0] is not None]
        for n, t in enumerate(outline):                 # texts that no shape shows
            if n not in used and t[1].strip():
                if t[0] in _TITLES and not title:
                    title = [self._title(t), t[0] == 6]
                else:
                    blocks = self._blocks(t)
                    if blocks:
                        found.append(((0, 0), deck._slide_text(blocks)))
        cover = bool(title and (title[1] or geometry == 0))
        if not title:
            title = [deck.title_from(found), False]
        body = deck.arrange(found, self.width, cover, geometry in (8, 9, 13), self.width // 13)
        info = _find(d, 0x03F9, *where)
        hidden = bool(info and info[2] - info[1] >= 12 and u16(d, info[1] + 10) & 4)
        text = ""
        page = self._object(notes[note], 0x03F0) if note in notes else None
        if page:
            texts = []
            self._notes(page[0], page[1], texts)
            text = "\n".join(t for t in texts if t.strip()).strip("\n")
        return deck.Slide(title=title[0] if title else "", body=body, notes=text, cover=cover, hidden=hidden)

    def _notes(self, i, end, out):
        for k, _inst, a, b in _records(self.d, i, end):
            if k == 0xF00D:
                out += [re.sub("[\r\x0b]", "\n", t[1]) for t in self._texts(a, b) if t[0] == 2]
            elif k in (0x040C, 0xF002, 0xF003, 0xF004):
                self._notes(a, b, out)


def read(data):
    """(slides, pictures)"""
    return _Reader(data).slides()
