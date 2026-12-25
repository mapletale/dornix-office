"""Formatted documents as text: Markdown on the screen, DOCX, ODT and HTML on the disk.

A document is a list of blocks:
    ("h", level, spans)  ("p", align, spans)  ("li", depth, number or None, spans)  ("q", spans)
    ("code", [lines])  ("table", [[spans]], [align])  ("hr",)  ("page",)
align: "" "c" "r". spans: [(text, marks, link)], marks: a string of the letters b i u s c (code).
"""

import html
import io
import re
import zipfile
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape, quoteattr

from ded.i18n import _
from ded.textutil import display_width

from .base import FormatError

_BAD = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
PAGE = "\\newpage"


def _x(text):
    return escape(_BAD.sub("\ufffd", text))


# ================================================================ Markdown -> blocks
_LINK = re.compile(r"\[((?:\\.|[^\]\\])*)\]\(((?:[^()\s]|\([^()\s]*\))*)(?:\s+\"[^\"]*\")?\)")
_AUTO = re.compile(r"<((?:https?|mailto|ftp):[^>\s]+)>")
_MARKS = [("***", "bi"), ("**", "b"), ("__", "b"), ("~~", "s"), ("*", "i"), ("_", "i")]


def parse_inline(text, marks="", link=None):
    out = []
    buf = []

    def flush():
        if buf:
            out.append(("".join(buf), marks, link))
            del buf[:]

    i = 0
    while i < len(text):
        ch = text[i]
        if ch == "\\" and i + 1 < len(text) and text[i + 1] in "\\`*_{}[]()#+-.!~<>|\n":
            buf.append(text[i + 1])
            i += 2
            continue
        if text.startswith("___", i):       # a place to write in by hand
            n = len(text) - len(text[i:].lstrip("_")) - i
            buf.append("_" * n)
            i += n
            continue
        if ch == "`":
            n = len(text) - len(text[i:].lstrip("`")) - i
            j = text.find("`" * n, i + n)
            if j > 0:
                flush()
                out.append((text[i + n:j].strip() or text[i + n:j], marks + "c", link))
                i = j + n
                continue
        if ch == "[" and link is None:
            m = _LINK.match(text, i)
            if m:
                flush()
                out += parse_inline(m.group(1), marks, m.group(2))
                i = m.end()
                continue
        if ch == "<":
            m = _AUTO.match(text, i)
            if m:
                flush()
                out.append((m.group(1).replace("mailto:", "", 1), marks, m.group(1)))
                i = m.end()
                continue
            m = re.compile(r"<u>(.*?)</u>", re.S | re.I).match(text, i)
            if m:
                flush()
                out += parse_inline(m.group(1), marks + "u" * ("u" not in marks), link)
                i = m.end()
                continue
            m = re.compile(r"<br\s*/?>", re.I).match(text, i)
            if m:
                buf.append("\n")
                i = m.end()
                continue
        done = False
        for sign, mark in _MARKS:
            if not text.startswith(sign, i) or mark[0] in marks:
                continue
            if text[i + len(sign):i + len(sign) + 1].isspace() or i and (text[i - 1].isalnum() if sign[0] == "_" else
                                                                          sign == "*" and text[i - 1].isdigit()):
                continue
            j = _closing(text, i + len(sign), sign)
            if j > 0:
                flush()
                out += parse_inline(text[i + len(sign):j], marks + mark, link)
                i = j + len(sign)
                done = True
                break
        if done:
            continue
        buf.append(ch)
        i += 1
    flush()
    return out


def _closing(text, i, sign):
    """Where the closing mark is, or -1."""
    start = i
    while True:
        j = text.find(sign, i)
        if j < 0:
            return -1
        if j > start and not text[j - 1].isspace() and text[j - 1] != "\\":
            after = text[j + len(sign):j + len(sign) + 1]
            if sign[0] == "_" and after.isalnum() or len(sign) == 1 and after == sign:
                i = j + (2 if after == sign else 1)
                continue
            if len(sign) == 1 and text[j - 1] == sign:
                i = j + 1
                continue
            return j
        i = j + 1


_HEAD = re.compile(r"(#{1,6})\s+(.*?)\s*#*\s*$")
_ITEM = re.compile(r"(\s*)([-*+•]|\d{1,4}[.)])\s+(.*)$")
_RULE = re.compile(r"\s*([-*_])(\s*\1){2,}\s*$")
_ROW = re.compile(r"\s*\|.*\|\s*$")


def parse(text):
    blocks = []
    lines = text.split("\n")
    para = []           # lines of the paragraph that is being read
    into = None         # the block that they continue: a list item or a quotation

    def flush():
        nonlocal into
        if para:
            t = ""
            for k, ln in enumerate(para):
                last = k == len(para) - 1
                hard = not last and (ln.endswith("  ") or ln.endswith("\\"))
                part = (ln[:-1] if ln.endswith("\\") and not last else ln).strip()
                t += part + ("" if last else "\n" if hard else " ")
            align = ""
            m = re.match(r"->\s*(.*?)\s*(<-)?$", t, re.S)
            if m and into is None:
                align, t = ("c" if m.group(2) else "r"), m.group(1)
            spans = parse_inline(t)
            blocks.append(into + (spans,) if into else ("p", align, spans))
            del para[:]
        into = None

    i = 0
    depths = []
    while i < len(lines):
        ln = lines[i]
        s = ln.strip()
        if s.startswith("```") or s.startswith("~~~"):
            flush()
            code = []
            i += 1
            while i < len(lines) and not lines[i].strip().startswith(s[:3]):
                code.append(lines[i])
                i += 1
            blocks.append(("code", code))
            i += 1
            continue
        if not s:
            flush()
            i += 1
            continue
        if s == PAGE or s == "\x0c":
            flush()
            blocks.append(("page",))
            i += 1
            continue
        m = _HEAD.match(s)
        if m:
            flush()
            blocks.append(("h", len(m.group(1)), parse_inline(m.group(2))))
            i += 1
            continue
        if len(para) == 1 and into is None and re.match(r"(=+|-+)$", s):
            t = para.pop()
            blocks.append(("h", 1 if s[0] == "=" else 2, parse_inline(t.strip())))
            i += 1
            continue
        if _RULE.match(ln):
            flush()
            blocks.append(("hr",))
            i += 1
            continue
        if _ROW.match(ln):
            flush()
            rows = []
            while i < len(lines) and _ROW.match(lines[i]):
                rows.append(_cells(lines[i]))
                i += 1
            align = []
            if len(rows) > 1 and all(re.fullmatch(r":?-+:?", c) for c in rows[1]):
                align = ["c" if c[0] == c[-1] == ":" and len(c) > 1 else "r" if c[-1] == ":" else "" for c in rows[1]]
                del rows[1]
            n = max(map(len, rows))
            blocks.append(("table", [[parse_inline(c) for c in r + [""] * (n - len(r))] for r in rows],
                           (align + [""] * n)[:n]))
            continue
        m = _ITEM.match(ln)
        if m and (len(m.group(1)) < 12):
            flush()
            space = len(m.group(1).expandtabs(4))
            if not blocks or blocks[-1][0] != "li":
                depths = []
            while depths and depths[-1] > space:
                depths.pop()
            if not depths or depths[-1] < space:
                depths.append(space)
            mark = m.group(2)
            into = ("li", len(depths) - 1, int(mark[:-1]) if mark[0].isdigit() else None)
            para.append(m.group(3))
            i += 1
            continue
        if s.startswith(">"):
            if into != ("q",):
                flush()
                into = ("q",)
            para.append(re.sub(r"^\s*>\s?", "", ln))
            i += 1
            continue
        if into == ("q",):
            flush()
        lead = len(ln) - len(ln.lstrip(" "))
        if lead >= 16 and into is None:     # moved to the right with spaces, as in a letter
            flush()
            blocks.append(("p", "%d" % lead, parse_inline(s)))
            i += 1
            continue
        if para and s.startswith("->"):
            flush()
        para.append(ln)
        i += 1
    flush()
    return blocks


def _cells(line):
    return [c.strip().replace("\\|", "|") for c in re.split(r"(?<!\\)\|", line.strip()[1:-1])]


# ================================================================ blocks -> Markdown
def _spans_text(spans, cell=False):
    out = []
    # marks around a run: spaces must stay outside
    for text, marks, link in _join(spans):
        if "c" in marks:
            t = "`%s`" % text if "`" not in text else "`` %s ``" % text
        else:
            t = re.sub(r"(_{3,}|[\\`*]|~~|(?<!\w)_|_(?!\w)|(?<=\])\()", lambda m: "\\~\\~" if m.group(0) == "~~" else
                       ("\\" if len(m.group(0)) == 1 else "") + m.group(0), text)
            t = re.sub(r"\[(?=[^\]]*\]\()", r"\\[", t)
        lead, core, tail = re.fullmatch(r"(\s*)(.*?)(\s*)", t, re.S).groups()
        if core:
            if "s" in marks:
                core = "~~%s~~" % core
            if "i" in marks:
                core = "*%s*" % core
            if "b" in marks:
                core = "**%s**" % core
            if "u" in marks:
                core = "<u>%s</u>" % core
            if link:
                core = "<%s>" % link if link in (text, "mailto:" + text) and ":" in link else \
                    "[%s](%s)" % (core, _link_text(link))
        out.append(lead + core + tail)
    t = "".join(out)
    if cell:
        return t.replace("|", "\\|").replace("\n", "<br>")
    return t


def _link_text(link):
    link = link.replace(" ", "%20")
    return link if re.fullmatch(r"(?:[^()\s]|\([^()\s]*\))*", link) else link.replace(")", "%29").replace("(", "%28")


def _join(spans):
    out = []
    for text, marks, link in spans:
        if not text:
            continue
        marks = "".join(sorted(marks))
        if not text.strip() and out and out[-1][2] == link and "c" not in marks + out[-1][1]:     # a space takes the look of its neighbour
            marks = out[-1][1]
        if out and out[-1][1:] == (marks, link):
            out[-1] = (out[-1][0] + text, marks, link)
        else:
            out.append((text, marks, link))
    return out


def _start_safe(t):
    """A paragraph that begins like a list or a heading must stay a paragraph."""
    return re.sub(r"^(_{3,}\s*$|#{1,6}\s|[-+•]\s|>|\||->|(\d{1,4})[.)]\s)",
                  lambda m: m.group(2) + "\\" + m.group(0)[len(m.group(2)):] if m.group(2) else "\\" + m.group(0), t)


def show(blocks):
    """Markdown that is pleasant to read and to edit."""
    out = []
    before = top = None
    for b in blocks:
        kind = b[0]
        other = kind == "li" and not b[1] and top is not None and top != (b[2] is None)     # bullets, then numbers
        top = (b[2] is None if not b[1] else top) if kind == "li" else None
        if out and not (kind == before == "li" and not other) and not (kind == "p" and b[1].isdigit() and before == "indent"):
            out.append("")
        before = "indent" if kind == "p" and b[1].isdigit() else kind
        if kind == "h":
            out.append("#" * b[1] + " " + _spans_text(b[2]).replace("\n", " "))
        elif kind == "p":
            t = _start_safe(_spans_text(b[2])).replace("\n", "  \n")
            if b[1] == "c":
                t = "-> %s <-" % t
            elif b[1] == "r":
                t = "-> " + t
            elif b[1]:
                t = " " * int(b[1]) + t
            out += t.split("\n")
        elif kind == "li":
            mark = "- " if b[2] is None else "%d. " % b[2]
            pad = "   " * b[1]
            t = _spans_text(b[3]).replace("\n", "  \n" + pad + " " * len(mark))
            out += (pad + mark + t).split("\n")
        elif kind == "q":
            out += ["> " + ln for ln in _spans_text(b[1]).replace("\n", "  \n").split("\n")]
        elif kind == "code":
            out += ["```"] + b[1] + ["```"]
        elif kind == "hr":
            out.append("---")
        elif kind == "page":
            out.append(PAGE)
        elif kind == "table":
            rows = [[_spans_text(c, True) for c in r] for r in b[1]]
            w = [max(3, max(display_width(r[i]) for r in rows)) for i in range(len(rows[0]))]
            w = [min(x, 40) for x in w]

            def line(r):
                cells = []
                for i, c in enumerate(r):
                    gap = " " * max(0, w[i] - display_width(c))
                    cells.append(gap + c if b[2][i] == "r" else c + gap)
                return "| " + " | ".join(cells) + " |"
            out.append(line(rows[0]))
            out.append("|" + "|".join((":" if a == "c" else "-") + "-" * w[i] + (":" if a else "-") for i, a in enumerate(b[2])) + "|")
            out += [line(r) for r in rows[1:]]
    return "\n".join(out)


def plain(spans):
    return "".join(t for t, _m, _l in spans)


# ================================================================ HTML
def _spans_html(spans):
    out = []
    for text, marks, link in spans:
        t = html.escape(_BAD.sub("\ufffd", text)).replace("\n", "<br>")
        for m, tag in (("c", "code"), ("s", "s"), ("u", "u"), ("i", "em"), ("b", "strong")):
            if m in marks:
                t = "<%s>%s</%s>" % (tag, t, tag)
        if link:
            t = '<a href="%s">%s</a>' % (html.escape(link), t)
        out.append(t)
    return "".join(out)


_CSS = ("body{font-family:Georgia,'Times New Roman',serif;max-width:46em;margin:2em auto;padding:0 1em;line-height:1.5;"
        "color:#111;background:#fff}h1,h2,h3,h4{font-family:Arial,sans-serif;line-height:1.2}"
        "table{border-collapse:collapse;margin:1em 0}td,th{border:1px solid #bbb;padding:4px 8px;text-align:left}"
        "th{background:#f2f2f2}pre,code{font-family:Consolas,'DejaVu Sans Mono',monospace;font-size:.92em}"
        "pre{background:#f6f6f6;padding:.7em;white-space:pre-wrap}blockquote{border-left:3px solid #bbb;margin-left:0;"
        "padding-left:1em;color:#444}.page{page-break-before:always}@media print{body{max-width:none;margin:0}}")


def html_page(title, body):
    return ("<!DOCTYPE html>\n<html><head><meta charset=\"utf-8\"><title>%s</title>\n<style>%s</style></head>\n"
            "<body>\n%s\n</body></html>\n" % (html.escape(_BAD.sub("\ufffd", title)), _CSS, body))


def html_table(title, rows):
    out = ["<h1>%s</h1>" % html.escape(title), "<table>"]
    for i, r in enumerate(rows):
        tag = "td" if i else "th"
        out.append("<tr>%s</tr>" % "".join("<%s>%s</%s>" % (tag, html.escape(_BAD.sub("\ufffd", str(c))).replace("\n", "<br>"), tag)
                                           for c in r))
    return html_page(title, "\n".join(out + ["</table>"]))


def to_html(blocks, title="Document"):
    out = []
    stack = []          # open lists

    def close(depth):
        while len(stack) > depth:
            out.append("</li></%s>" % stack.pop())

    for b in blocks:
        kind = b[0]
        if kind != "li":
            close(0)
        if kind == "h":
            out.append("<h%d>%s</h%d>" % (b[1], _spans_html(b[2]), b[1]))
        elif kind == "p":
            style = {"": "", "c": ' style="text-align:center"', "r": ' style="text-align:right"'}.get(
                b[1], ' style="margin:0 0 0 %sch"' % b[1])
            out.append("<p%s>%s</p>" % (style, _spans_html(b[2])))
        elif kind == "li":
            tag = "ul" if b[2] is None else "ol"
            close(b[1] + 1)
            if len(stack) == b[1] + 1 and stack[-1] != tag:
                close(b[1])
            if len(stack) == b[1] + 1:
                out.append("</li>")
            while len(stack) < b[1] + 1:
                out.append("<%s%s>" % (tag, ' start="%d"' % b[2] if b[2] not in (None, 1) else ""))
                stack.append(tag)
                if len(stack) < b[1] + 1:
                    out.append("<li>")
            out.append("<li>" + _spans_html(b[3]))
        elif kind == "q":
            out.append("<blockquote>%s</blockquote>" % _spans_html(b[1]))
        elif kind == "code":
            out.append("<pre>%s</pre>" % html.escape("\n".join(b[1])))
        elif kind == "hr":
            out.append("<hr>")
        elif kind == "page":
            out.append('<div class="page"></div>')
        elif kind == "table":
            out.append("<table>")
            for i, r in enumerate(b[1]):
                tag = "th" if i == 0 else "td"
                out.append("<tr>" + "".join("<%s%s>%s</%s>" % (
                    tag, {"c": ' style="text-align:center"', "r": ' style="text-align:right"'}.get(a, ""), _spans_html(c), tag)
                    for c, a in zip(r, b[2])) + "</tr>")
            out.append("</table>")
    close(0)
    return html_page(title, "\n".join(out))


# ================================================================ DOCX: writing
_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'


def _docx_styles():
    out = [_HEADER + '<w:styles xmlns:w="%s"><w:docDefaults><w:rPrDefault><w:rPr>'
           '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="24"/><w:szCs w:val="24"/>'
           '</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
           '</w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
           '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/></w:style>'
           '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/>'
           '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/>'
           '<w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>' % _W]
    for i, size in enumerate((36, 30, 26, 24, 24, 24), 1):
        out.append('<w:style w:type="paragraph" w:styleId="Heading%d"><w:name w:val="heading %d"/><w:basedOn w:val="Normal"/>'
                   '<w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="%d" w:after="100"/>'
                   '<w:outlineLvl w:val="%d"/></w:pPr><w:rPr><w:b/>%s<w:color w:val="1F3864"/><w:sz w:val="%d"/><w:szCs w:val="%d"/></w:rPr></w:style>'
                   % (i, i, 320 if i == 1 else 240, i - 1, "<w:i/>" if i > 4 else "", size, size))
    out.append('<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:basedOn w:val="Normal"/><w:qFormat/>'
               '<w:pPr><w:pBdr><w:left w:val="single" w:sz="12" w:space="10" w:color="BBBBBB"/></w:pBdr><w:ind w:left="400"/></w:pPr>'
               '<w:rPr><w:color w:val="444444"/></w:rPr></w:style>'
               '<w:style w:type="paragraph" w:styleId="Code"><w:name w:val="Code"/><w:basedOn w:val="Normal"/><w:pPr>'
               '<w:shd w:val="clear" w:color="auto" w:fill="F6F6F6"/><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
               '<w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/><w:sz w:val="20"/></w:rPr></w:style>'
               '<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/>'
               '<w:pPr><w:spacing w:after="40"/></w:pPr></w:style>'
               '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/>'
               '<w:u w:val="single"/></w:rPr></w:style></w:styles>')
    return "".join(out)


def _docx_run(text, marks, link=False):
    pr = ""
    if link:
        pr += '<w:rStyle w:val="Hyperlink"/>'
    if "c" in marks:
        pr += '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/>'
    for m, tag in (("b", "<w:b/>"), ("i", "<w:i/>"), ("s", "<w:strike/>")):
        if m in marks:
            pr += tag
    if "u" in marks:
        pr += '<w:u w:val="single"/>'
    pr = "<w:rPr>%s</w:rPr>" % pr if pr else ""
    out = []
    for i, line in enumerate(text.split("\n")):
        if i:
            out.append("<w:r>%s<w:br/></w:r>" % pr)
        for k, part in enumerate(line.split("\t")):
            if k:
                out.append("<w:r>%s<w:tab/></w:r>" % pr)
            if part:
                out.append('<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (pr, _x(part)))
    return "".join(out)


def to_docx(blocks, title=""):
    links = {}
    nums = []           # start number of every ordered list

    def runs(spans, bold=False):
        out = []
        for text, marks, link in spans:
            if bold and "b" not in marks:
                marks += "b"
            r = _docx_run(text, marks, bool(link))
            if link:
                rid = links.setdefault(link, "rIdL%d" % (len(links) + 1))
                r = '<w:hyperlink r:id="%s">%s</w:hyperlink>' % (rid, r)
            out.append(r)
        return "".join(out)

    def para(spans, pr="", bold=False):
        return "<w:p>%s%s</w:p>" % ("<w:pPr>%s</w:pPr>" % pr if pr else "", runs(spans, bold))

    body = []
    open_lists = {}     # depth: number of the ordered list that goes on there
    for i, b in enumerate(blocks):
        kind = b[0]
        if kind != "li":
            open_lists = {}
        if kind == "h":
            body.append(para(b[2], '<w:pStyle w:val="Heading%d"/>' % b[1]))
        elif kind == "p":
            pr = {"": "", "c": '<w:jc w:val="center"/>', "r": '<w:jc w:val="right"/>'}.get(b[1])
            if pr is None:
                pr = '<w:spacing w:after="0"/><w:ind w:left="%d"/>' % (int(b[1]) * 120)
            body.append(para(b[2], pr))
        elif kind == "li":
            depth = min(b[1], 8)
            for d in [d for d in open_lists if d > depth]:
                del open_lists[d]
            if b[2] is None:
                num = 1
                open_lists.pop(depth, None)
            else:
                if depth not in open_lists:
                    nums.append((depth, b[2]))
                    open_lists[depth] = len(nums) + 1
                num = open_lists[depth]
            body.append(para(b[3], '<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="%d"/><w:numId w:val="%d"/></w:numPr>'
                             % (depth, num)))
        elif kind == "q":
            body.append(para(b[1], '<w:pStyle w:val="Quote"/>'))
        elif kind == "code":
            for ln in b[1] or [""]:
                body.append(para([(ln, "", None)], '<w:pStyle w:val="Code"/>'))
            body.append('<w:p><w:pPr><w:spacing w:after="0"/></w:pPr></w:p>')
        elif kind == "hr":
            body.append('<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="AAAAAA"/></w:pBdr></w:pPr></w:p>')
        elif kind == "page":
            body.append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')
        elif kind == "table":
            n = len(b[2])
            w = [max(4, min(60, max(display_width(plain(r[k])) for r in b[1]))) for k in range(n)]
            w = [x * 9638 // sum(w) for x in w]
            border = "".join('<w:%s w:val="single" w:sz="4" w:space="0" w:color="999999"/>' % s
                             for s in ("top", "left", "bottom", "right", "insideH", "insideV"))
            t = ['<w:tbl><w:tblPr><w:tblW w:w="9638" w:type="dxa"/><w:tblBorders>%s</w:tblBorders></w:tblPr><w:tblGrid>%s</w:tblGrid>'
                 % (border, "".join('<w:gridCol w:w="%d"/>' % x for x in w))]
            for k, r in enumerate(b[1]):
                t.append("<w:tr>" + ("<w:trPr><w:tblHeader/></w:trPr>" if k == 0 else ""))
                for c, cell in enumerate(r):
                    jc = {"c": '<w:jc w:val="center"/>', "r": '<w:jc w:val="right"/>'}.get(b[2][c], "")
                    t.append('<w:tc><w:tcPr><w:tcW w:w="%d" w:type="dxa"/>%s</w:tcPr>%s</w:tc>' % (
                        w[c], '<w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/>' if k == 0 else "",
                        para(cell, '<w:spacing w:before="20" w:after="20"/>' + jc, bold=k == 0)))
                t.append("</w:tr>")
            body.append("".join(t) + '</w:tbl><w:p><w:pPr><w:spacing w:after="0"/></w:pPr></w:p>')
    doc = (_HEADER + '<w:document xmlns:w="%s" xmlns:r="%s"><w:body>%s<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
           '<w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="708" w:footer="708" w:gutter="0"/>'
           '</w:sectPr></w:body></w:document>' % (_W, _R, "".join(body)))

    def levels(ordered, start=1):
        out = []
        for d in range(9):
            fmt, text = ("decimal", "%%%d." % (d + 1)) if ordered else ("bullet", "•◦▪"[d % 3])
            out.append('<w:lvl w:ilvl="%d"><w:start w:val="%d"/><w:numFmt w:val="%s"/><w:lvlText w:val="%s"/><w:lvlJc w:val="left"/>'
                       '<w:pPr><w:ind w:left="%d" w:hanging="360"/></w:pPr></w:lvl>' % (d, start, fmt, text, 720 + d * 360))
        return "".join(out)

    numbering = [_HEADER + '<w:numbering xmlns:w="%s">' % _W]
    for k in range(len(nums) + 1):
        numbering.append('<w:abstractNum w:abstractNumId="%d"><w:multiLevelType w:val="hybridMultilevel"/>%s</w:abstractNum>'
                         % (k, levels(k > 0, nums[k - 1][1] if k else 1)))
    numbering += ['<w:num w:numId="%d"><w:abstractNumId w:val="%d"/></w:num>' % (k + 1, k) for k in range(len(nums) + 1)]
    numbering.append("</w:numbering>")
    ct = 'application/vnd.openxmlformats-officedocument.wordprocessingml.%s+xml'
    parts = {
        "[Content_Types].xml": _HEADER + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>' +
        "".join('<Override PartName="/word/%s.xml" ContentType="%s"/>' % (n, ct % k) for n, k in
                (("document", "document.main"), ("styles", "styles"), ("numbering", "numbering"))) +
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>',
        "_rels/.rels": _HEADER + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="%s/officeDocument" Target="word/document.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" '
        'Target="docProps/core.xml"/></Relationships>' % _R,
        "docProps/core.xml": _HEADER + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>%s</dc:title></cp:coreProperties>' % _x(title),
        "word/document.xml": doc, "word/styles.xml": _docx_styles(), "word/numbering.xml": "".join(numbering),
        "word/_rels/document.xml.rels": _HEADER + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="%s/styles" Target="styles.xml"/><Relationship Id="rId2" Type="%s/numbering" Target="numbering.xml"/>'
        % (_R, _R) + "".join('<Relationship Id="%s" Type="%s/hyperlink" Target=%s TargetMode="External"/>' % (rid, _R, quoteattr(_BAD.sub("", u)))
                             for u, rid in links.items()) + "</Relationships>",
    }
    return _zip(parts)


def _zip(parts, first=None):
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        if first:
            z.writestr(zipfile.ZipInfo(first), parts.pop(first))
        for name, text in parts.items():
            z.writestr(name, text)
    return out.getvalue()


# ================================================================ reading
MAX_XML = 200 << 20


def open_zip(data):
    try:
        z = zipfile.ZipFile(io.BytesIO(data))
        if sum(i.file_size for i in z.infolist()) > 1 << 30:
            raise FormatError(_("The file is too big"))
        return z
    except zipfile.BadZipFile:
        raise FormatError(_("The file is damaged or is not a document"))


def read_xml(z, name):
    """A part of a zipped document; None if there is no such part."""
    try:
        if z.getinfo(name).file_size > MAX_XML:
            raise FormatError(_("The file is too big"))
        data = z.read(name)
    except KeyError:
        return None
    if b"<!DOCTYPE" in data[:2000] and b"<!ENTITY" in data:
        raise FormatError(_("The file is damaged or is not a document"))
    try:
        return ET.fromstring(data)
    except ET.ParseError as e:
        raise FormatError("%s: %s" % (name, e))


def read_document(data):
    """(blocks, title, names of what is lost)"""
    z = open_zip(data)
    names = set(z.namelist())
    if "word/document.xml" in names:
        return _read_docx(z, names)
    if "content.xml" in names:
        return _read_odt(z, names)
    raise FormatError(_("The file is damaged or is not a document"))


def _w(tag):
    return "{%s}%s" % (_W, tag)


def _on(pr, tag):
    el = pr.find(_w(tag)) if pr is not None else None
    return el is not None and el.get(_w("val"), "1") not in ("0", "false", "none", "off")


def _read_docx(z, names):
    root = read_xml(z, "word/document.xml")
    styles = {}
    st = read_xml(z, "word/styles.xml")
    for s in st.iter(_w("style")) if st is not None else ():
        name = s.find(_w("name"))
        based = s.find(_w("basedOn"))
        ppr = s.find(_w("pPr"))
        lvl = ppr.find(_w("outlineLvl")) if ppr is not None else None
        num = ppr.find(_w("numPr")) if ppr is not None else None
        styles[s.get(_w("styleId"))] = ((name.get(_w("val")) if name is not None else "").lower(),
                                        based.get(_w("val")) if based is not None else None,
                                        int(lvl.get(_w("val"), 9)) + 1 if lvl is not None else 0, num, s.find(_w("rPr")), ppr)
    links = {}
    rels = read_xml(z, "word/_rels/document.xml.rels")
    for r in rels if rels is not None else ():
        if r.get("TargetMode") == "External":
            links[r.get("Id")] = r.get("Target")
    formats = _docx_numbering(read_xml(z, "word/numbering.xml"))
    counters = {}
    lost = set()
    tags = {el.tag for el in root.iter()}
    for tag, about in ((_w("drawing"), _("pictures")), (_w("pict"), _("pictures")), (_w("object"), _("pictures")),
                       (_w("commentReference"), _("comments")), (_w("ins"), _("marks of changes")),
                       (_w("del"), _("marks of changes"))):
        if tag in tags:
            lost.add(about)
    for n in names:
        if re.match(r"word/(header|footer)\d*\.xml$", n):
            part = read_xml(z, n)
            if part is not None and "".join(t.text or "" for t in part.iter(_w("t"))).strip():
                lost.add(_("headers and footers"))
    looks = [rpr for rpr in root.iter(_w("rPr"))
             if rpr.find(_w("color")) is not None or rpr.find(_w("sz")) is not None or rpr.find(_w("highlight")) is not None]
    if looks:
        lost.add(_("fonts and colors"))

    def style_of(ppr):
        ps = ppr.find(_w("pStyle")) if ppr is not None else None
        sid = ps.get(_w("val")) if ps is not None else None
        level, name, num, seen = 0, "", None, 0
        while sid in styles and seen < 12:
            n, based, lvl, numpr, _rpr, _ppr = styles[sid]
            name = name or n
            m = re.match(r"heading (\d)$", n)
            level = level or lvl or (int(m.group(1)) if m else 1 if n == "title" else 0)
            num = num if num is not None else numpr
            sid, seen = based, seen + 1
        return level, name, num

    def look(ppr, tag):
        """An attribute of the paragraph: its own or that of its style."""
        el = ppr.find(_w(tag)) if ppr is not None else None
        ps = ppr.find(_w("pStyle")) if ppr is not None else None
        sid, seen = ps.get(_w("val")) if ps is not None else None, 0
        while el is None and sid in styles and seen < 12:
            el = styles[sid][5].find(_w(tag)) if styles[sid][5] is not None else None
            sid, seen = styles[sid][1], seen + 1
        return el

    def side(ppr):
        jc = look(ppr, "jc")
        return {"center": "c", "right": "r", "end": "r"}.get(jc.get(_w("val")), "") if jc is not None else ""

    notes, boxes = [], []           # [(part, number)] in the order of the text; texts of frames

    def spans_of(p, bold_heading=False):
        out = []

        def run(r, link):
            pr = r.find(_w("rPr"))
            marks = "".join(m for m, tag in (("b", "b"), ("i", "i"), ("s", "strike"), ("u", "u")) if _on(pr, tag))
            rs = pr.find(_w("rStyle")) if pr is not None else None
            base = styles.get(rs.get(_w("val"))) if rs is not None else None
            if base is not None and base[4] is not None:
                marks += "".join(m for m, tag in (("b", "b"), ("i", "i")) if m not in marks and _on(base[4], tag))
            if link:
                marks = marks.replace("u", "")
            if _on(pr, "vanish"):
                return
            fonts = pr.find(_w("rFonts")) if pr is not None else None
            if fonts is not None and re.match(r"(Courier|Consolas|.*Mono)", fonts.get(_w("ascii")) or ""):
                marks += "c"
            if bold_heading:
                marks = marks.replace("b", "")
            t = []
            for el in r:
                tag = el.tag.rpartition("}")[2]
                if tag == "t":
                    t.append(el.text or "")
                elif tag == "tab":
                    t.append("\t")
                elif tag in ("br", "cr"):
                    if el.get(_w("type")) == "page":
                        t.append("\x0c")
                    else:
                        t.append("\n")
                elif tag == "noBreakHyphen":
                    t.append("-")
                elif tag == "sym":
                    try:
                        ch = int(el.get(_w("char"), "0"), 16)
                    except ValueError:
                        ch = 0
                    t.append(chr(ch) if 32 < ch < 0xE000 else "•")
                elif tag == "ruby":                 # the reading is above the letters, here it follows them
                    for part in ("rubyBase", "rt"):
                        got = "".join(x.text or "" for x in el.iter(_w("t")) if any(x in list(k.iter()) for k in el.findall(_w(part))))
                        t.append(got if part == "rubyBase" else "(%s)" % got if got else "")
                elif tag in ("footnoteReference", "endnoteReference"):
                    notes.append((tag[:-9] + "s", el.get(_w("id"))))
                    t.append("[%d]" % len(notes))
                elif tag in ("drawing", "pict", "object", "AlternateContent"):
                    new = next((c for c in el if c.tag.endswith("}Choice")), el)
                    boxes.extend(b for b in new.iter(_w("txbxContent")))
            if t:
                out.append(("".join(t), marks, link))

        def walk(el, link):
            for c in el:
                tag = c.tag.rpartition("}")[2]
                if tag == "r":
                    run(c, link)
                elif tag == "hyperlink":
                    walk(c, links.get(c.get("{%s}id" % _R)) or link)
                elif tag in ("ins", "smartTag", "sdt", "sdtContent", "fldSimple", "customXml", "moveTo", "bdo", "dir"):
                    walk(c, link)
                elif tag in ("oMath", "oMathPara"):
                    out.append(("".join(t.text or "" for t in c.iter() if t.tag.endswith("/math}t")), "", None))
        walk(p, None)
        return _join(out)

    blocks = []

    def frames():
        """Texts in frames come after the paragraph where the frame is fixed."""
        while boxes:
            walk_body(boxes.pop(0))

    def walk_body(el):
        for c in el:
            tag = c.tag.rpartition("}")[2]
            if tag == "p":
                paragraph(c)
                frames()
            elif tag == "tbl":
                table(c)
                frames()
            elif tag in ("sdt", "sdtContent", "customXml", "ins"):
                walk_body(c)

    def table(tbl):
        rows, align = [], []

        def parts(el, tag):
            """Rows or cells, also those inside of content controls."""
            for c in el:
                if c.tag == _w(tag):
                    yield c
                elif c.tag in (_w("sdt"), _w("sdtContent"), _w("customXml"), _w("ins")):
                    yield from parts(c, tag)
        for tr in parts(tbl, "tr"):
            row = []
            for tc in parts(tr, "tc"):
                cell = []
                for p in tc.iter(_w("p")):
                    s = spans_of(p)
                    if s and cell:
                        cell.append(("\n", "", None))
                    cell += s
                    turn = side(p.find(_w("pPr")))
                    if len(row) >= len(align):
                        align.append(turn)
                    elif turn and len(rows) == 1:
                        align[len(row)] = turn
                row.append(cell)
                span = tc.find(_w("tcPr") + "/" + _w("gridSpan"))
                if span is not None:
                    try:
                        row += [[]] * min(50, int(span.get(_w("val"), 1)) - 1)
                    except ValueError:
                        pass
            if row:
                rows.append(row)
        if rows:
            n = max(map(len, rows))
            rows = [r + [[]] * (n - len(r)) for r in rows]
            rows[0] = [[(t, m.replace("b", ""), k) for t, m, k in c] for c in rows[0]]
            blocks.append(("table", rows, (align + [""] * n)[:n]))

    def paragraph(p):
        ppr = p.find(_w("pPr"))
        level, name, num = style_of(ppr)
        own = ppr.find(_w("numPr")) if ppr is not None else None
        num = own if own is not None else num
        spans = spans_of(p, bool(level))
        text = plain(spans)
        new = look(ppr, "pageBreakBefore")
        if new is not None and new.get(_w("val"), "1") not in ("0", "false", "off") and blocks and blocks[-1][0] != "page" and "\x0c" not in text:
            blocks.append(("page",))
        if "\x0c" in text:
            before, _f, after = text.partition("\x0c")
            if not before.strip():
                blocks.append(("page",))
                spans = [(t.replace("\x0c", ""), m, k) for t, m, k in spans]
                if not after.strip():
                    return
            else:
                spans = [(t.replace("\x0c", "\n"), m, k) for t, m, k in spans]
        if not text.strip():
            bdr = ppr.find(_w("pBdr")) if ppr is not None else None
            if bdr is not None:
                blocks.append(("hr",))
            return
        if name == "code" or name.startswith("html preformatted"):
            line = plain(spans)
            if blocks and blocks[-1][0] == "code":
                blocks[-1][1].append(line)
            else:
                blocks.append(("code", line.split("\n")))
            return
        if level:
            blocks.append(("h", min(level, 6), spans))
            return
        if num is not None:
            nid, lvl = num.find(_w("numId")), num.find(_w("ilvl"))
            nid = nid.get(_w("val")) if nid is not None else None
            depth = int(lvl.get(_w("val"), 0)) if lvl is not None else 0
            fmt = formats.get(nid)
            if fmt:
                kind, start = fmt.get(depth, ("bullet", 1))
                if kind == "bullet" or kind == "none":
                    number = None
                else:
                    c = counters.setdefault(nid, {})
                    c[depth] = c.get(depth, start - 1) + 1
                    for d in [d for d in c if d > depth]:
                        del c[d]
                    number = c[depth]
                blocks.append(("li", depth, number, spans))
                return
        if name.startswith(("list bullet", "list number")):
            blocks.append(("li", 0, None, spans))
            return
        if "quote" in name:
            blocks.append(("q", spans))
            return
        ind = ppr.find(_w("ind")) if ppr is not None else None
        align = side(ppr)
        if not align and ind is not None:
            try:
                left = int(float(ind.get(_w("left")) or ind.get(_w("start")) or 0)) // 120
                align = str(min(left, 60)) if left >= 16 else ""
            except ValueError:
                pass
        blocks.append(("p", align, spans))

    for body in root.findall(_w("body")):
        walk_body(body)
    if notes:
        texts = {}
        for part in ("footnotes", "endnotes"):
            top = read_xml(z, "word/%s.xml" % part)
            for note in top if top is not None else ():
                texts[part, note.get(_w("id"))] = note
        inside = {el.get(_w("id")): el for tag in ("footnoteReference", "endnoteReference") for el in root.iter(_w(tag)) if len(el)}
        tail = []
        found = [texts.get(n) if n in texts else inside.get(n[1]) for n in notes]
        for i, note in enumerate(found, 1):
            spans = []
            for p in note.iter(_w("p")) if note is not None else ():
                s = spans_of(p)
                spans += ([("\n", "", None)] if spans and s else []) + s
            if plain(spans).strip():
                spans[0] = (spans[0][0].lstrip(),) + spans[0][1:]
                tail.append(("p", "", [("[%d] " % i, "", None)] + spans))
        blocks += [("hr",)] * bool(tail) + tail
    _tidy_depths(blocks)
    return blocks, _core_title(z), sorted(lost)


def _tidy_depths(blocks):
    """Lists that begin deep: Markdown knows only one step at a time."""
    prev = -1
    for i, b in enumerate(blocks):
        if b[0] != "li":
            prev = -1
            continue
        d = min(b[1], prev + 1)
        if d != b[1]:
            blocks[i] = ("li", d) + b[2:]
        prev = d


def _core_title(z):
    core = read_xml(z, "docProps/core.xml")
    for el in core if core is not None else ():
        if el.tag.endswith("}title"):
            return el.text or ""
    return ""


def _docx_numbering(root):
    """{numId: {level: (format, start)}}"""
    if root is None:
        return {}
    kinds = {}
    for a in root.findall(_w("abstractNum")):
        levels = {}
        for lvl in a.findall(_w("lvl")):
            fmt, start = lvl.find(_w("numFmt")), lvl.find(_w("start"))
            try:
                levels[int(lvl.get(_w("ilvl"), 0))] = (fmt.get(_w("val")) if fmt is not None else "decimal",
                                                      int(start.get(_w("val"), 1)) if start is not None else 1)
            except ValueError:
                pass
        kinds[a.get(_w("abstractNumId"))] = levels
    out = {}
    for n in root.findall(_w("num")):
        a = n.find(_w("abstractNumId"))
        out[n.get(_w("numId"))] = kinds.get(a.get(_w("val")) if a is not None else None, {})
    return out


# ================================================================ ODT
_O = "urn:oasis:names:tc:opendocument:xmlns:"
_ONS = {"office": _O + "office:1.0", "style": _O + "style:1.0", "text": _O + "text:1.0", "table": _O + "table:1.0",
        "fo": _O + "xsl-fo-compatible:1.0", "xlink": "http://www.w3.org/1999/xlink", "dc": "http://purl.org/dc/elements/1.1/",
        "meta": _O + "meta:1.0"}


def _q(name):
    p, n = name.split(":")
    return "{%s}%s" % (_ONS[p], n)


def _odt_text(text):
    out = []
    for i, line in enumerate(text.split("\n")):
        if i:
            out.append("<text:line-break/>")
        for k, part in enumerate(line.split("\t")):
            if k:
                out.append("<text:tab/>")
            t = _x(part)
            t = re.sub(r"  +", lambda m: ' <text:s text:c="%d"/>' % (len(m.group(0)) - 1), t)
            out.append(re.sub(r"^ ", "<text:s/>", t))
    return "".join(out)


def to_odt(blocks, title=""):
    looks = {}          # marks: name of an automatic style

    def spans(items, bold=False):
        out = []
        for text, marks, link in items:
            marks = "".join(sorted(set(marks + ("b" if bold else ""))))
            t = _odt_text(text)
            if marks:
                t = '<text:span text:style-name="%s">%s</text:span>' % (looks.setdefault(marks, "T%d" % (len(looks) + 1)), t)
            if link:
                t = '<text:a xlink:type="simple" xlink:href=%s>%s</text:a>' % (quoteattr(_BAD.sub("", link)), t)
            out.append(t)
        return "".join(out)

    body, indents, tables = [], set(), []
    depth = [0]

    def close(to):
        while depth[0] > to:
            body.append("</text:list-item></text:list>")
            depth[0] -= 1

    kinds = []
    for b in blocks:
        kind = b[0]
        if kind != "li":
            close(0)
            kinds = []
        if kind == "h":
            body.append('<text:h text:style-name="Heading_20_%d" text:outline-level="%d">%s</text:h>' % (b[1], b[1], spans(b[2])))
        elif kind == "p":
            name = {"": "Text_20_body", "c": "Pc", "r": "Pr"}.get(b[1])
            if name is None:
                name = "Pi%s" % b[1]
                indents.add(int(b[1]))
            body.append('<text:p text:style-name="%s">%s</text:p>' % (name, spans(b[2])))
        elif kind == "li":
            want, style = b[1] + 1, "LB" if b[2] is None else "LN"
            if depth[0] >= want and kinds[want - 1] != style:
                close(want - 1)
            close(want)
            del kinds[depth[0]:]
            if depth[0] == want:
                body.append("</text:list-item>")
            else:
                while depth[0] < want:
                    body.append('<text:list text:style-name="%s">' % style)
                    depth[0] += 1
                    kinds.append(style)
                    if depth[0] < want:
                        body.append("<text:list-item>")
            start = ' text:start-value="%d"' % b[2] if b[2] is not None else ""
            body.append('<text:list-item%s><text:p text:style-name="List">%s</text:p>' % (start, spans(b[3])))
        elif kind == "q":
            body.append('<text:p text:style-name="Quotations">%s</text:p>' % spans(b[1]))
        elif kind == "code":
            for ln in b[1] or [""]:
                body.append('<text:p text:style-name="Preformatted_20_Text">%s</text:p>' % _odt_text(ln))
        elif kind == "hr":
            body.append('<text:p text:style-name="Horizontal_20_Line"/>')
        elif kind == "page":
            body.append('<text:p text:style-name="Pp"/>')
        elif kind == "table":
            tables.append(1)
            n = len(b[2])
            body.append('<table:table table:name="%d"><table:table-column table:number-columns-repeated="%d"/>' % (len(tables), n))
            for k, r in enumerate(b[1]):
                row = "".join('<table:table-cell table:style-name="%s" office:value-type="string"><text:p text:style-name="C%s">%s</text:p>'
                              '</table:table-cell>' % ("Ch" if k == 0 else "Cc", b[2][c] or "l", spans(cell, k == 0)) for c, cell in enumerate(r))
                row = "<table:table-row>%s</table:table-row>" % row
                body.append("<table:table-header-rows>%s</table:table-header-rows>" % row if k == 0 else row)
            body.append("</table:table>")
    close(0)
    auto = []
    for marks, name in looks.items():
        pr = "".join(v for m, v in (("b", ' fo:font-weight="bold"'), ("i", ' fo:font-style="italic"'),
                                    ("u", ' style:text-underline-style="solid"'), ("s", ' style:text-line-through-style="solid"'),
                                    ("c", ' style:font-name="Courier New" fo:font-family="Courier New"')) if m in marks)
        auto.append('<style:style style:name="%s" style:family="text"><style:text-properties%s/></style:style>' % (name, pr))

    def pstyle(name, pr, parent="Text_20_body"):
        auto.append('<style:style style:name="%s" style:family="paragraph" style:parent-style-name="%s"><style:paragraph-properties %s/>'
                    '</style:style>' % (name, parent, pr))
    pstyle("Pc", 'fo:text-align="center"')
    pstyle("Pr", 'fo:text-align="end"')
    pstyle("Pp", 'fo:break-before="page"')
    pstyle("Cl", 'fo:margin-bottom="0cm"')
    pstyle("Cc", 'fo:margin-bottom="0cm" fo:text-align="center"')
    pstyle("Cr", 'fo:margin-bottom="0cm" fo:text-align="end"')
    for n in sorted(indents):
        pstyle("Pi%d" % n, 'fo:margin-left="%.2fcm" fo:margin-bottom="0cm"' % (n * 0.21))
    for name, more in (("Ch", ' fo:background-color="#f2f2f2"'), ("Cc", "")):
        auto.append('<style:style style:name="%s" style:family="table-cell"><style:table-cell-properties fo:padding="0.1cm" '
                    'fo:border="0.5pt solid #999999"%s/></style:style>' % (name, more))
    for name, tag in (("LB", '<text:list-level-style-bullet text:level="%d" text:bullet-char="•">'),
                      ("LN", '<text:list-level-style-number text:level="%d" style:num-suffix="." style:num-format="1">')):
        auto.append('<text:list-style style:name="%s">' % name)
        for d in range(1, 11):
            auto.append(tag % d + '<style:list-level-properties text:list-level-position-and-space-mode="label-alignment">'
                        '<style:list-level-label-alignment text:label-followed-by="listtab" fo:text-indent="-0.6cm" fo:margin-left="%.1fcm"/>'
                        '</style:list-level-properties></text:list-level-style-%s>' % (d * 0.8 + 0.4, "bullet" if name == "LB" else "number"))
        auto.append("</text:list-style>")
    ns = " ".join('xmlns:%s="%s"' % kv for kv in _ONS.items())
    styles = ['<style:default-style style:family="paragraph"><style:text-properties fo:font-size="12pt" fo:font-family="Calibri"/></style:default-style>'
              '<style:style style:name="Standard" style:family="paragraph"/>'
              '<style:style style:name="Text_20_body" style:display-name="Text body" style:family="paragraph" style:parent-style-name="Standard">'
              '<style:paragraph-properties fo:margin-bottom="0.21cm" fo:line-height="110%"/></style:style>'
              '<style:style style:name="List" style:family="paragraph" style:parent-style-name="Text_20_body">'
              '<style:paragraph-properties fo:margin-bottom="0.07cm"/></style:style>'
              '<style:style style:name="Quotations" style:family="paragraph" style:parent-style-name="Text_20_body">'
              '<style:paragraph-properties fo:margin-left="0.7cm" fo:border-left="1.5pt solid #bbbbbb" fo:padding-left="0.3cm"/></style:style>'
              '<style:style style:name="Preformatted_20_Text" style:display-name="Preformatted Text" style:family="paragraph" style:parent-style-name="Standard">'
              '<style:text-properties fo:font-family="Courier New" fo:font-size="10pt"/></style:style>'
              '<style:style style:name="Horizontal_20_Line" style:display-name="Horizontal Line" style:family="paragraph" style:parent-style-name="Standard">'
              '<style:paragraph-properties fo:margin-bottom="0.5cm" fo:border-bottom="0.5pt solid #aaaaaa"/></style:style>']
    for i, size in enumerate((18, 15, 13, 12, 12, 12), 1):
        styles.append('<style:style style:name="Heading_20_%d" style:display-name="Heading %d" style:family="paragraph" style:parent-style-name="Standard" '
                      'style:next-style-name="Text_20_body" style:default-outline-level="%d"><style:paragraph-properties fo:margin-top="0.45cm" '
                      'fo:margin-bottom="0.18cm" fo:keep-with-next="always"/><style:text-properties fo:font-size="%dpt" fo:font-weight="bold" fo:color="#1f3864"/>'
                      '</style:style>' % (i, i, i, size))
    parts = {
        "mimetype": "application/vnd.oasis.opendocument.text",
        "META-INF/manifest.xml": _HEADER + '<manifest:manifest xmlns:manifest="%smanifest:1.0" manifest:version="1.2">' % _O +
        "".join('<manifest:file-entry manifest:full-path="%s" manifest:media-type="%s"/>' % e for e in (
            ("/", "application/vnd.oasis.opendocument.text"), ("content.xml", "text/xml"), ("styles.xml", "text/xml"), ("meta.xml", "text/xml"))) +
        "</manifest:manifest>",
        "content.xml": _HEADER + '<office:document-content %s office:version="1.2"><office:automatic-styles>%s</office:automatic-styles>'
        '<office:body><office:text>%s</office:text></office:body></office:document-content>' % (ns, "".join(auto), "".join(body)),
        "styles.xml": _HEADER + '<office:document-styles %s office:version="1.2"><office:styles>%s</office:styles><office:automatic-styles>'
        '<style:page-layout style:name="pm1"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin-top="2cm" '
        'fo:margin-bottom="2cm" fo:margin-left="2cm" fo:margin-right="2cm"/></style:page-layout></office:automatic-styles><office:master-styles>'
        '<style:master-page style:name="Standard" style:page-layout-name="pm1"/></office:master-styles></office:document-styles>' % (ns, "".join(styles)),
        "meta.xml": _HEADER + '<office:document-meta %s office:version="1.2"><office:meta><dc:title>%s</dc:title></office:meta></office:document-meta>'
        % (ns, _x(title)),
    }
    return _zip(parts, "mimetype")


def _read_odt(z, names):
    root = read_xml(z, "content.xml")
    text = root.find(_q("office:body") + "/" + _q("office:text"))
    if text is None:
        raise FormatError(_("The file is damaged or is not a document"))
    sheets = [root, read_xml(z, "styles.xml")]
    looks, paras, lists = {}, {}, {}
    for part in sheets:
        if part is None:
            continue
        for s in part.iter(_q("style:style")):
            name, family = s.get(_q("style:name")), s.get(_q("style:family"))
            tp, pp = s.find(_q("style:text-properties")), s.find(_q("style:paragraph-properties"))
            marks = ""
            if tp is not None:
                w = tp.get(_q("fo:font-weight"), "")
                marks = ("b" if w == "bold" or w.isdigit() and int(w) >= 600 else "") + ("i" if tp.get(_q("fo:font-style")) == "italic" else "") + \
                    ("u" if tp.get(_q("style:text-underline-style"), "none") != "none" else "") + \
                    ("s" if tp.get(_q("style:text-line-through-style"), "none") != "none" else "") + \
                    ("c" if re.match(r"'?(Courier|Consolas|.*Mono)", tp.get(_q("fo:font-family")) or tp.get(_q("style:font-name")) or "") else "")
            if family == "text":
                looks[name] = marks
            elif family == "paragraph":
                align = pp.get(_q("fo:text-align")) if pp is not None else None
                left = re.match(r"([\d.]+)cm", (pp.get(_q("fo:margin-left")) or "") if pp is not None else "")
                paras[name] = (s.get(_q("style:display-name")) or name, s.get(_q("style:parent-style-name")), align, marks,
                               pp is not None and pp.get(_q("fo:break-before")) == "page", float(left.group(1)) if left else 0)
        for s in part.iter(_q("text:list-style")):
            lists[s.get(_q("style:name"))] = {
                int(lv.get(_q("text:level"), 1)) - 1: lv.tag == _q("text:list-level-style-number") and lv.get(_q("style:num-format")) != ""
                for lv in s if lv.get(_q("text:level"))}
    lost = set()
    tags = {el.tag for el in text.iter()}
    if any(t.endswith("}frame") for t in tags):
        lost.add(_("pictures"))
    if _q("office:annotation") in tags:
        lost.add(_("comments"))
    if _q("text:tracked-changes") in tags:
        lost.add(_("marks of changes"))

    notes, boxes = [], []

    def spans_of(p, drop=""):
        out = []

        def add(t, marks, link):
            if t:
                out.append((t, "".join(m for m in marks if m not in drop), link))

        def walk(el, marks, link):
            add(re.sub(r"[ \t\r\n]+", " ", el.text) if el.text else "", marks, link)
            for c in el:
                tag = c.tag.rpartition("}")[2]
                if tag == "s":
                    try:
                        add(" " * min(1000, int(c.get(_q("text:c"), "1"))), marks, link)
                    except ValueError:
                        add(" ", marks, link)
                elif tag == "tab":
                    add("\t", marks, link)
                elif tag == "line-break":
                    add("\n", marks, link)
                elif tag == "span":
                    more = looks.get(c.get(_q("text:style-name")), "")
                    walk(c, marks + "".join(m for m in more if m not in marks and not (link and m == "u")), link)
                elif tag == "a":
                    walk(c, marks.replace("u", ""), c.get(_q("xlink:href")))
                elif tag == "note":
                    notes.append(c.find(_q("text:note-body")))
                    add("[%d]" % len(notes), marks, link)
                elif tag == "frame":
                    boxes.extend(b for b in c if b.tag.endswith("}text-box"))
                elif tag in ("annotation", "tracked-changes", "soft-page-break"):
                    pass
                else:
                    walk(c, marks, link)
                add(re.sub(r"[ \t\r\n]+", " ", c.tail) if c.tail else "", marks, link)
        name = p.get(_q("text:style-name"))
        base = paras.get(name)
        walk(p, base[3] if base and not drop else "", None)
        return _join(out)

    blocks = []

    def info(p):
        """(names of the style and its ancestors, alignment, new page, left margin)"""
        name, names_, align, page, left, n = p.get(_q("text:style-name")), [], None, False, 0, 0
        while name in paras and n < 12:
            shown, parent, al, _m, pb, mg = paras[name]
            names_.append(shown.lower())
            align = align or al
            left = left or mg
            page = page or pb and n == 0
            name, n = parent, n + 1
        if name:
            names_.append(name.replace("_20_", " ").lower())
        return names_, {"center": "c", "end": "r", "right": "r"}.get(align, ""), page, left

    def frames():
        """Texts in frames come after the paragraph where the frame is fixed."""
        while boxes:
            walk(boxes.pop(0))

    def walk(el, depth=-1, styles=None, first=None):
        for c in el:
            frames()
            tag = c.tag.rpartition("}")[2]
            if tag == "h":
                try:
                    lv = int(c.get(_q("text:outline-level"), "1"))
                except ValueError:
                    lv = 1
                s = spans_of(c, "b")
                if plain(s).strip():
                    blocks.append(("h", max(1, min(lv, 6)), s))
            elif tag == "p":
                names_, align, page, left = info(c)
                if page:
                    blocks.append(("page",))
                s = spans_of(c)
                if "horizontal line" in names_:
                    blocks.append(("hr",))
                elif "preformatted text" in names_:
                    t = plain(s).split("\n")
                    if blocks and blocks[-1][0] == "code":
                        blocks[-1][1].extend(t)
                    else:
                        blocks.append(("code", t))
                elif not plain(s).strip():
                    continue
                elif depth >= 0 and first is not None:
                    blocks.append(("li", depth, first[0], s))
                    first = None
                elif depth >= 0:
                    blocks.append(("li", depth, None, s))
                elif "quotations" in names_:
                    blocks.append(("q", s))
                elif "title" in names_:
                    blocks.append(("h", 1, s))
                else:
                    if not align and left >= 3.3:
                        align = str(min(60, int(left / 0.21 + 0.5)))
                    blocks.append(("p", align, s))
            elif tag == "list":
                style = c.get(_q("text:style-name")) or styles
                ordered = lists.get(style, {}).get(depth + 1, False)
                n = 0
                for item in c:
                    if not item.tag.endswith(("}list-item", "}list-header")):
                        continue
                    v = item.get(_q("text:start-value"))
                    n = int(v) if v and v.isdigit() else n + 1
                    walk(item, depth + 1, style, (n if ordered else None,))
            elif tag == "table":
                rows, align = [], []
                for tr in c.iter(_q("table:table-row")):
                    row = []
                    for cell in tr:
                        if not cell.tag.endswith(("}table-cell", "}covered-table-cell")):
                            continue
                        got = []
                        for p in cell.iter(_q("text:p")):
                            s = spans_of(p)
                            if got and s:
                                got.append(("\n", "", None))
                            got += s
                            if len(row) >= len(align):
                                align.append(info(p)[1])
                        row += [got] * min(100, int(cell.get(_q("table:number-columns-repeated"), "1") or 1))
                    if row:
                        rows.append(row)
                if rows:
                    n = max(map(len, rows))
                    rows = [r + [[]] * (n - len(r)) for r in rows]
                    rows[0] = [[(t, m.replace("b", ""), k) for t, m, k in x] for x in rows[0]]
                    blocks.append(("table", rows, (align + [""] * n)[:n]))
            elif tag in ("section", "table-of-content", "index-body", "list-item", "numbered-paragraph"):
                walk(c, depth, styles)
            elif tag == "frame":
                boxes.extend(b for b in c if b.tag.endswith("}text-box"))
        frames()

    walk(text)
    if notes:
        tail = []
        for i, body in enumerate(notes, 1):
            spans = []
            for p in body.iter(_q("text:p")) if body is not None else ():
                s = spans_of(p)
                spans += ([("\n", "", None)] if spans and s else []) + s
            if plain(spans).strip():
                tail.append(("p", "", [("[%d] " % i, "", None)] + spans))
        blocks += [("hr",)] * bool(tail) + tail
    _tidy_depths(blocks)
    title = ""
    meta = read_xml(z, "meta.xml")
    for el in meta.iter() if meta is not None else ():
        if el.tag == _q("dc:title"):
            title = el.text or ""
    return blocks, title, sorted(lost)
