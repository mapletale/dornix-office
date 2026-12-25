"""RTF: reading into the blocks of markup.py and writing from them."""

import re

from ded.i18n import _

from .oldfile import CHARSETS, Builder, _joined, decode_bytes, field_link, symbol

_TOKEN = re.compile(rb"\\([a-zA-Z]{1,32})(-?\d{1,10})? ?|\\'([0-9a-fA-F]{2})|\\(.)|([{}])|[\r\n]+|([^\\{}\r\n]+)", re.S)
# groups without text for the reader
_SKIP = set("""fonttbl colortbl stylesheet info pict object objdata header headerl headerr headerf footer footerl footerr footerf
listtable listoverridetable revtbl rsidtbl generator themedata colorschememapping datastore latentstyles xmlnstbl filetbl
bkmkstart bkmkend comment annotation atnid atnauthor atndate atnref atntime atnparent template userprops mmathPr fldinst
pntext pntxta pntxtb pnseclvl listtext nonshppict shpinst panose falt wgrffmtfilter private1 background do ftnsep ftnsepc
ftncn aftnsep aftnsepc aftncn defchp defpap docvar nonesttables sp""".split())
_LETTERS = {"par": "\n", "line": "\n", "tab": "\t", "emdash": "\u2014", "endash": "\u2013", "lquote": "\u2018", "rquote": "\u2019",
            "ldblquote": "\u201c", "rdblquote": "\u201d", "bullet": "\u2022", "emspace": "\u2003", "enspace": "\u2002", "qmspace": "\u2005"}


class _State:
    __slots__ = ("marks", "font", "uc", "skip", "dest", "hidden", "codec")

    def __init__(self, old=None):
        for k in self.__slots__:
            setattr(self, k, getattr(old, k) if old else {"marks": "", "font": None, "uc": 1, "codec": None}.get(k, False))


class _Para:
    def __init__(self):
        self.reset()

    def reset(self):
        self.align, self.style, self.outline, self.table, self.depth = "", None, 9, False, 1
        self.list, self.level, self.bullet, self.left, self.ruled = None, 0, None, 0, False


def read(data):
    """(blocks, title, names of what is lost)"""
    b = Builder()
    s, stack, p = _State(), [], _Para()
    fonts, styles, levels, overrides = {}, {}, {}, {}
    codec, lost, title = "cp1252", set(), []
    spans, fields, notes = [], [], []
    raw = bytearray()               # bytes in an old code page, waiting to be decoded together
    skip_chars = 0
    high = None                     # first half of a letter outside of the main plane
    now = {}                        # what is being read in the tables of fonts, styles and lists
    pos, n = 0, len(data)
    in_note = []                    # the text of the page while a footnote is read

    def put(text):
        nonlocal high
        if s.skip or s.hidden or not text:
            return
        if high is not None:
            if "\udc00" <= text[0] <= "\udfff":
                text = (high + text[0]).encode("utf-16-le", "surrogatepass").decode("utf-16-le", "replace") + text[1:]
            high = None
        if "\ud800" <= text[-1] <= "\udbff":
            high, text = text[-1], text[:-1]
        if not text:
            return
        link = next((f for f in reversed(fields) if f), None)
        font = fonts.get(s.font, ("", None, ""))
        marks = s.marks.replace("u", "") if link else s.marks
        if font[2] == "modern" or re.match("Courier|Consolas|.*Mono", font[0]):
            marks += "c"
        spans.append((text, marks, link))

    def flush():
        if raw:
            font = fonts.get(s.font, ("", None, ""))
            data_ = bytes(raw)
            del raw[:]
            if font[1] == 2 and s.codec is None:
                put("".join(symbol(c, font[0]) for c in data_))
            else:
                put(decode_bytes(data_, s.codec or CHARSETS.get(font[1]) or codec))

    def end_paragraph(new_page=False):
        flush()
        line, spans[:] = list(spans), []
        if p.table:
            b.in_cell(line, p.align)
            return
        level = styles.get(p.style, (0, ""))[0] or (p.outline + 1 if p.outline < 9 else 0)
        name = styles.get(p.style, (0, ""))[1]
        plain = "".join(x[0] for x in line)
        if p.ruled and not plain.strip():
            b.block(("hr",))
        elif level:
            b.heading(min(level, 6), line)
        elif name in ("code", "html preformatted", "macro") and plain.strip():
            b.code(plain)
        elif "quote" in name and plain.strip():
            b.block(("q", _joined(line)))
        elif p.list in overrides and levels.get(overrides[p.list]):
            kinds = levels[overrides[p.list]]
            kind, start = kinds[min(p.level, len(kinds) - 1)]
            b.item(p.level, None if kind in (23, 255) else b.count(p.list, p.level, start), line)
        elif p.bullet is not None:
            b.item(p.level, b.count("pn", p.level) if p.bullet else None, line)
        else:
            b.paragraph(line, p.align or (str(min(p.left // 120, 60)) if p.left // 120 >= 16 else ""))
        if new_page:
            b.page()

    while pos < n:
        m = _TOKEN.match(data, pos)
        if m is None:
            pos += 1
            continue
        pos = m.end()
        word, arg, byte, sign, brace, text = m.groups()
        if text is not None:
            if skip_chars:
                k = min(skip_chars, len(text))
                skip_chars, text = skip_chars - k, text[k:]
            if s.dest and text:
                now["text"] = now.get("text", b"") + text
                if s.dest == "title":
                    title.append(decode_bytes(text, codec))
            elif text and not s.skip:
                raw.extend(text)
            continue
        if byte is not None:
            if skip_chars:
                skip_chars -= 1
            elif s.dest:
                now["text"] = now.get("text", b"") + bytes((int(byte, 16),))
                if s.dest == "title":
                    title.append(decode_bytes(bytes((int(byte, 16),)), codec))
            elif not s.skip:
                raw.append(int(byte, 16))
            continue
        if brace == b"{":
            flush()
            stack.append(s)
            s = _State(s)
            s.dest = s.dest if s.dest in ("fonts", "styles", "lists", "over") else False
            if s.dest and s.dest != "lists":
                now["text"] = b""
            skip_chars = 0
            continue
        if brace == b"}":
            flush()
            skip_chars = 0
            if not stack:
                break
            old, s = s, stack.pop()
            if old.dest == "fonts" and "f" in now:
                name = decode_bytes(now.get("text", b""), "cp1252").strip(" ;")
                if name:
                    fonts[now.pop("f")] = (name, now.pop("charset", None), now.pop("family", ""))
            elif old.dest == "styles" and s.dest == "styles":
                name = decode_bytes(now.get("text", b""), codec).strip(" ;").lower()
                k = re.match(r"(?:heading|заголовок|titre) (\d)", name)
                out = now.pop("outline", 9)
                if now.get("para", True):
                    styles[now.pop("s", 0)] = (int(k.group(1)) if k else 1 if name in ("title", "название", "titre")
                                               else out + 1 if out < 9 else 0, name)
                now.clear()
            elif old.dest == "instruction" and fields:
                fields[-1] = field_link(decode_bytes(bytes(now.pop("inst", b"")), codec)) or fields[-1]
            elif old.dest == "field" and fields:
                fields.pop()
            elif old.dest == "note" and in_note:
                line = [x for x in spans]
                kept, sign_ = in_note.pop()
                spans[:] = kept
                notes.append([(sign_ + " ", "", None)] + [(t.lstrip() if i == 0 else t, a, c) for i, (t, a, c) in enumerate(line)])
            continue
        if sign is not None:
            c = sign
            if skip_chars and c not in b"*":
                skip_chars -= 1
            elif c == b"*":
                # an extension: known ones are read, others are passed over with their group
                k = re.compile(rb"\s*\\([a-z]+)").match(data, pos)
                w = k.group(1).decode() if k else ""
                if w not in ("shppict", "listtable", "listoverridetable", "fldinst", "cs", "ts", "pn", "shpinst", "shptxt", "listpicture", "upr", "ud"):
                    s.skip = True
                elif w == "ud":         # the same once more, in Unicode
                    del title[:]
            elif c in b"\\{}":
                if s.dest == "title":
                    title.append(c.decode())
                elif not s.skip:
                    raw.extend(c)
            elif c == b"~":
                flush()
                put("\xa0")
            elif c == b"_":
                flush()
                put("\u2011")
            elif c in b"\r\n":
                end_paragraph() if not s.skip and not s.dest else None
            continue
        if word is None:
            continue
        w = word.decode("ascii")
        v = int(arg) if arg else None
        if w == "bin":
            pos += max(0, v or 0)
            continue
        if w == "u":
            flush()
            code = (v or 0) % 65536
            skip_chars = s.uc
            if s.dest == "title":
                title.append(chr(code))
            elif not s.dest:
                put(symbol(code, fonts.get(s.font, ("",))[0]) if 0xF000 <= code <= 0xF0FF else chr(code))
            continue
        if skip_chars and w != "uc":
            skip_chars -= 1
            continue
        if w == "uc":
            s.uc = v or 0
            continue
        # ---------------- tables of the document
        if w == "fonttbl":
            s.dest = "fonts"
        elif w == "stylesheet":
            s.dest = "styles"
        elif w == "listtable":
            s.dest = "lists"
        elif w == "listoverridetable":
            s.dest = "over"
        elif w == "title":
            s.dest = "title"
        elif s.dest == "fonts":
            if w == "f":
                now["f"] = v
            elif w == "fcharset":
                now["charset"] = v
            elif w in ("fmodern", "froman", "fswiss", "fnil", "fscript", "fdecor", "ftech"):
                now["family"] = w[1:]
            elif w in ("falt", "panose", "fontemb"):
                s.skip, s.dest = True, "other"
        elif s.dest == "styles":
            if w == "s":
                now["s"], now["para"] = v, True
            elif w in ("cs", "ts", "ds"):
                now["para"] = False
            elif w == "outlinelevel":
                now["outline"] = v if v is not None else 9
        elif s.dest == "lists":
            if w == "list":
                now["levels"] = []
            elif w == "listlevel":
                now.setdefault("levels", []).append([23, 1])
            elif w in ("levelnfc", "levelnfcn") and now.get("levels"):
                now["levels"][-1][0] = v or 0
            elif w == "levelstartat" and now.get("levels"):
                now["levels"][-1][1] = 1 if v is None else v
            elif w == "listid":
                levels[v] = now.pop("levels", [])
        elif s.dest == "over":
            if w == "listid":
                now["id"] = v
            elif w == "ls":
                overrides[v] = now.get("id")
        elif s.skip and w != "pict":
            pass
        elif w == "fldinst":
            s.skip, s.dest = True, "instruction"
            k, depth = pos, 1
            while k < n and depth:          # the instruction as plain text
                c = data[k:k + 1]
                depth += (c == b"{") - (c == b"}")
                k += 2 if c == b"\\" else 1
            inst = re.sub(rb"\\[a-zA-Z]+-?\d* ?|[{}\r\n]|\\\*", lambda x: b"\\l " if x.group().strip() == b"\\l" else b"", data[pos:k - 1])
            now["inst"] = inst.replace(b"\\\\", b"\\")
        elif w == "field":
            flush()
            s.dest = "field"
            fields.append(None)
        elif w == "fldrslt":
            pass
        elif w == "footnote":
            flush()
            sign_ = "[%d]" % (len(notes) + len(in_note) + 1)
            spans.append((sign_, "", None))
            in_note.append((list(spans), sign_))
            spans[:] = []
            s.dest, s.marks = False, ""
            s.dest = "note"
            stack.append(s)                 # its text is read as the usual one, in a state of its own
            s = _State(s)
            s.dest = False
            k = _group_end(data, pos)       # and the group is closed twice
            data = data[:k] + b"}" + data[k:]
            n += 1
        elif w in _SKIP:
            if w == "pict" or w == "object":
                lost.add(_("pictures"))
            elif w.startswith(("header", "footer")):
                lost.add(_("headers and footers"))
            elif w == "annotation":
                lost.add(_("comments"))
            s.skip = w != "nonesttables"
            if w == "nonesttables":
                s.skip = True
        # ---------------- letters
        elif w == "par" or w == "sect" or w == "page":
            if in_note:
                flush()
                spans.append(("\n", "", None))
            else:
                end_paragraph(w != "par")
        elif w in ("cell", "nestcell"):
            if w == "cell":
                p.table = True
                end_paragraph()
                b.end_cell()
            else:
                flush()
                spans.append(("\n", "", None))
        elif w == "row":
            flush()
            del spans[:]
            b.end_row()
        elif w in _LETTERS:
            flush()
            put(_LETTERS[w])
        # ---------------- looks of letters
        elif w in ("b", "i", "ul", "strike", "ulnone", "uld", "uldb", "ulw", "striked"):
            flush()
            mark = {"b": "b", "i": "i", "strike": "s", "striked": "s"}.get(w, "u")
            s.marks = s.marks.replace(mark, "")
            if v != 0 and w != "ulnone":
                s.marks += mark
        elif w == "plain":
            flush()
            s.marks, s.hidden, s.font = "", False, now.get("deff")
        elif w == "f":
            flush()
            s.font = v
        elif w == "v":
            flush()
            s.hidden = v != 0
        elif w == "deleted":
            flush()
            s.hidden = v != 0
            lost.add(_("marks of changes"))
        elif w == "revised":
            lost.add(_("marks of changes"))
        # ---------------- looks of paragraphs
        elif w == "pard":
            p.reset()
        elif w == "intbl":
            p.table = True
        elif w in ("ql", "qj", "qc", "qr"):
            p.align = {"qc": "c", "qr": "r"}.get(w, "")
        elif w == "s":
            p.style = v
        elif w == "outlinelevel":
            p.outline = v if v is not None else 9
        elif w == "li":
            p.left = v or 0
        elif w == "ls":
            p.list = v
        elif w == "ilvl":
            p.level = max(0, min(v or 0, 8))
        elif w == "pnlvlblt":
            p.bullet = False
        elif w in ("pnlvlbody", "pndec"):
            p.bullet = True if p.bullet is None else p.bullet
        elif w == "brdrb":
            p.ruled = True
        elif w == "pagebb":
            b.page()
        # ---------------- code pages
        elif w == "ansicpg" and v:
            codec = {65001: "utf-8", 10000: "mac_roman", 10007: "mac_cyrillic"}.get(v, "cp%d" % v)
        elif w == "mac":
            codec = "mac_roman"
        elif w == "pc":
            codec = "cp437"
        elif w == "pca":
            codec = "cp850"
        elif w == "deff":
            now["deff"] = v
            s.font = v
    flush()
    if spans:
        end_paragraph()
    blocks = b.done()
    if notes:
        blocks.append(("hr",))
        blocks += [("p", "", _strip_end(x)) for x in notes]
    return blocks, "".join(title).strip(), sorted(lost)


def _group_end(data, pos):
    """Where the brace is that closes the group with this place."""
    depth = 1
    for m in re.compile(rb"\\.|[{}]", re.S).finditer(data, pos):
        depth += (m.group() == b"{") - (m.group() == b"}")
        if not depth:
            return m.start()
    return len(data)


def _strip_end(spans):
    while spans and not spans[-1][0].strip():
        spans = spans[:-1]
    return spans


# ================================================================ writing
def _text(t):
    out = []
    for ch in t:
        c = ord(ch)
        if ch in "\\{}":
            out.append("\\" + ch)
        elif ch == "\n":
            out.append("\\line ")
        elif ch == "\t":
            out.append("\\tab ")
        elif ch == "\xa0":
            out.append("\\~")
        elif 32 <= c < 127:
            out.append(ch)
        elif c > 0xFFFF:
            pair = ch.encode("utf-16-le")
            out += ["\\u%d?" % int.from_bytes(pair[i:i + 2], "little", signed=True) for i in (0, 2)]
        elif c >= 127:
            out.append("\\u%d?" % (c if c < 32768 else c - 65536))
    return "".join(out)


def _spans(spans, extra=""):
    out = []
    for text, marks, link in spans:
        words = extra + "".join({"b": "\\b", "i": "\\i", "u": "\\ul", "s": "\\strike", "c": "\\f1"}.get(m, "") for m in marks)
        run = "{%s %s}" % (words, _text(text)) if words else _text(text)
        if link:
            address = _text(link.replace("\\", "\\\\").replace('"', "%22"))
            run = '{\\field{\\*\\fldinst{HYPERLINK "%s"}}{\\fldrslt{\\cf1\\ul %s}}}' % (address, run)
        out.append(run)
    return "".join(out)


def write(blocks, title=""):
    out = ["{\\rtf1\\ansi\\ansicpg1252\\uc1\\deff0{\\fonttbl{\\f0\\fswiss\\fcharset0 Calibri;}{\\f1\\fmodern\\fcharset0 Courier New;}}",
           "{\\colortbl;\\red31\\green79\\blue191;}{\\stylesheet{\\s0 Normal;}{\\s10 Quote;}{\\s11 Code;}",
           "".join("{\\s%d\\outlinelevel%d\\b\\fs%d heading %d;}" % (i, i - 1, z, i) for i, z in enumerate((36, 30, 26, 24, 24, 24), 1)), "}"]
    if title:
        out.append("{\\info{\\title %s}}" % _text(title))
    out.append("\\paperw11906\\paperh16838\\margl1134\\margr1134\\margt1134\\margb1134\\fs22\n")
    for b in blocks:
        kind = b[0]
        if kind == "h":
            size = (36, 30, 26, 24, 24, 24)[min(b[1], 6) - 1]
            out.append("\\pard\\s%d\\outlinelevel%d\\keepn\\sb240\\sa80{\\b\\fs%d %s}\\par\n" % (min(b[1], 6), min(b[1], 6) - 1, size, _spans(b[2])))
        elif kind == "p":
            look = {"c": "\\qc", "r": "\\qr", "": ""}.get(b[1])
            out.append("\\pard%s\\sa120 %s\\par\n" % (look if look is not None else "\\li%d" % (int(b[1]) * 120), _spans(b[2])))
        elif kind == "li":
            sign = "\\bullet" if b[2] is None else "%d." % b[2]
            pn = "{\\*\\pn\\pnlvlblt\\pnf0{\\pntxtb\\bullet}}" if b[2] is None else "{\\*\\pn\\pnlvlbody\\pndec\\pnstart%d{\\pntxta.}}" % b[2]
            out.append("\\pard{\\pntext %s\\tab}%s\\ilvl%d\\li%d\\fi-360 %s\\par\n" % (sign, pn, b[1], 360 * (b[1] + 1), _spans(b[3])))
        elif kind == "q":
            out.append("\\pard\\s10\\li720\\sa120 %s\\par\n" % _spans(b[1]))
        elif kind == "code":
            out.append("\\pard\\s11\\sa120{\\f1\\fs20 %s}\\par\n" % "\\line ".join(_text(ln) for ln in b[1]))
        elif kind == "hr":
            out.append("\\pard\\brdrb\\brdrs\\brdrw10\\brsp20\\par\\pard\n")
        elif kind == "page":
            out.append("\\page\n")
        elif kind == "table":
            rows, aligns = b[1], b[2]
            width = 9600 // max(1, len(aligns))
            border = "".join("\\clbrdr%s\\brdrs\\brdrw10" % side for side in "tlbr")
            for i, row in enumerate(rows):
                out.append("\\trowd\\trgaph108%s%s" % ("\\trhdr" if i == 0 else "", "".join(
                    "%s\\cellx%d" % (border, width * (k + 1)) for k in range(len(row)))))
                for k, cell in enumerate(row):
                    look = {"c": "\\qc", "r": "\\qr"}.get(aligns[k] if k < len(aligns) else "", "")
                    out.append("\\pard\\intbl%s %s\\cell" % (look, _spans(cell, "\\b" if i == 0 else "")))
                out.append("\\row\n")
            out.append("\\pard\\par\n")
    out.append("}")
    return "".join(out).encode("ascii", "replace")
