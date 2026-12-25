"""Web pages (HTML, MHT) as documents and as tables. Many programs write them under the names .doc and .xls."""

import codecs
import re
from html.parser import HTMLParser

from ded import encodings
from ded.i18n import _

from .base import FormatError
from .oldfile import Builder

_SKIP = {"script", "style", "noscript", "template", "svg", "math", "head", "xml", "object", "select", "textarea", "button", "iframe"}
_BLOCKS = {"p", "div", "section", "article", "header", "footer", "main", "aside", "nav", "address", "center", "form", "fieldset",
           "figure", "figcaption", "dl", "dt", "dd", "body", "legend", "details", "summary"}
_MARKS = {"b": "b", "strong": "b", "i": "i", "em": "i", "cite": "i", "var": "i", "dfn": "i", "u": "u", "ins": "u", "s": "s", "strike": "s",
          "del": "s", "code": "c", "tt": "c", "kbd": "c", "samp": "c"}
_VOID = {"br", "hr", "img", "input", "meta", "link", "col", "base", "area", "wbr", "param", "source", "embed"}


def page_of(data):
    """The page inside of a web archive (.mht)."""
    import email
    import email.policy
    message = email.message_from_bytes(data.lstrip(), policy=email.policy.compat32)
    for part in message.walk():
        if part.get_content_type() in ("text/html", "application/xhtml+xml"):
            return part.get_payload(decode=True) or b"", part.get_content_charset()
    raise FormatError(_("The file is damaged or is not a document"))


def text_of(data):
    """The source of a page or of a web archive."""
    charset = None
    if re.match(rb"\s*(?:From |MIME-Version:|Content-Type:|Subject:|Date:|X-)", data[:300], re.I):
        data, charset = page_of(data)
    if not data.startswith((codecs.BOM_UTF8, codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
        m = re.search(rb"<(?:meta|\?xml)[^>]*?(?:charset|encoding)\s*=\s*[\"']?([\w-]+)", data[:4096], re.I)
        charset = charset or (m.group(1).decode() if m else None)
        if charset and not charset.lower().startswith(("utf-16", "unicode")):
            try:
                if codecs.lookup(charset).name != "utf-8":
                    return data.decode("cp1252" if codecs.lookup(charset).name in ("iso8859-1", "ascii") else charset, "replace")
            except LookupError:
                pass
    return encodings.decode(data)[0].lstrip("\ufeff")


def _css(attrs):
    out = {}
    for part in (attrs.get("style") or "").split(";"):
        k, colon, v = part.partition(":")
        if colon:
            out[k.strip().lower()] = v.strip().lower()
    return out


def _bold(weight):
    return weight.startswith("bold") or weight.isdigit() and int(weight) >= 600


def _side(attrs, css):
    return {"center": "c", "right": "r", "end": "r"}.get((css.get("text-align") or attrs.get("align") or "").lower(), "")


class _Page(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.b = Builder()
        self.spans, self.stack, self.lists = [], [], []
        self.skip, self.pre, self.tables, self.quotes = 0, 0, 0, 0
        self.item = None            # (depth, number) of the point that begins
        self.level = 0
        self.title, self.in_title = "", False
        self.pictures = False

    # the text of a paragraph
    def flush(self):
        spans, self.spans = self.spans, []
        if self.pre:
            text = "".join(s[0] for s in spans).strip("\n")
            if text and not self.tables:
                self.b.code(text)
                return
        while spans and not spans[0][0].strip():
            spans.pop(0)
        while spans and not spans[-1][0].strip():
            spans.pop()
        if not spans:
            return
        spans[0] = (spans[0][0].lstrip(" \n"),) + spans[0][1:]
        spans[-1] = (spans[-1][0].rstrip(" \n"),) + spans[-1][1:]
        align = next((e[3] for e in reversed(self.stack) if e[3] is not None), "")
        if self.tables:
            self.b.in_cell(spans, align)
        elif self.level:
            self.b.heading(self.level, spans)
        elif self.item is not None:
            self.b.item(self.item[0], self.item[1], spans)
            self.item = None
        elif self.quotes:
            self.b.block(("q", spans))
        else:
            self.b.paragraph(spans, align)

    def handle_starttag(self, tag, attrs):
        tag = tag.rpartition(":")[2] if tag.startswith(("html:", "xhtml:")) else tag
        attrs = dict(attrs)
        css = _css(attrs)
        if tag == "title":
            self.in_title = not self.title
        if tag == "body":           # a head that was not closed
            self.skip = 0
            self.stack = [e for e in self.stack if e[0] not in _SKIP]
        hidden = tag in _SKIP or css.get("display") == "none" or css.get("mso-hide") == "all"
        if tag in _VOID:
            if self.skip:
                return
            if tag == "br":
                if css.get("page-break-before") == "always":
                    self.flush()
                    if not self.tables:
                        self.b.page()
                else:
                    self.spans.append(("\n", "", None))
            elif tag == "hr":
                self.flush()
                if not self.tables:
                    self.b.block(("hr",))
            elif tag == "img":
                self.pictures = True
                if attrs.get("alt", "").strip():
                    self.add("[%s]" % attrs["alt"].strip())
            return
        if not self.skip and not hidden:
            if tag in ("p", "li", "tr", "td", "th", "dt", "dd", "option"):      # closed by the next one
                self.close_open(tag)
            if tag in _BLOCKS or tag in ("li", "ul", "ol", "table", "tr", "td", "th", "blockquote", "pre", "caption") or re.match("h[1-6]$", tag):
                self.flush()
        marks = _MARKS.get(tag, "")
        if _bold(css.get("font-weight", "")):
            marks += "b"
        if css.get("font-style") in ("italic", "oblique"):
            marks += "i"
        if "underline" in css.get("text-decoration", ""):
            marks += "u"
        if "line-through" in css.get("text-decoration", ""):
            marks += "s"
        link = attrs.get("href") if tag == "a" and re.match(r"\s*(https?|mailto|ftp|tel):", attrs.get("href") or "", re.I) else None
        block = tag in _BLOCKS or tag in ("td", "th", "li", "table") or tag[:1] == "h" and tag[1:].isdigit()
        align = ("c" if tag == "center" else _side(attrs, css) or (None if tag != "table" else "")) if block else None
        self.stack.append((tag, marks, link, align, hidden))
        if hidden:
            self.skip += 1
        if self.skip:
            return
        if css.get("page-break-before") == "always" and not self.tables:
            self.b.page()
        if re.match("h[1-6]$", tag):
            self.level = int(tag[1])
        elif tag == "pre":
            self.pre += 1
        elif tag == "blockquote":
            self.quotes += 1
        elif tag in ("ul", "ol"):
            start = attrs.get("start") or ""
            self.lists.append([tag == "ol", int(start) - 1 if start.isdigit() else 0])
        elif tag == "li":
            if not self.lists:
                self.lists.append([False, 0])
            top = self.lists[-1]
            top[1] += 1
            self.item = len(self.lists) - 1, top[1] if top[0] else None
        elif tag == "table":
            self.tables += 1

    def close_open(self, tag):
        ends = {"td": ("tr", "table"), "th": ("tr", "table"), "tr": ("table",), "li": ("ul", "ol", "table"), "p": ("td", "th", "li", "div", "table"),
                "dt": ("dl",), "dd": ("dl",), "option": ("select",)}[tag]
        same = {"td": ("td", "th"), "th": ("td", "th"), "dt": ("dt", "dd"), "dd": ("dt", "dd")}.get(tag, (tag,))
        for e in reversed(self.stack):
            if e[0] in ends:
                return
            if e[0] in same:
                self.handle_endtag(e[0])
                return

    def handle_startendtag(self, tag, attrs):
        self.handle_starttag(tag, attrs)
        if tag not in _VOID:
            self.handle_endtag(tag)

    def handle_endtag(self, tag):
        if tag == "title":
            self.in_title = False
        if tag == "p" and not any(e[0] == "p" for e in self.stack) and not self.skip:
            self.flush()
        if not any(e[0] == tag for e in self.stack):
            return
        while self.stack:
            top = self.stack[-1][0]
            if not self.skip and (top in _BLOCKS or top in ("li", "ul", "ol", "table", "tr", "td", "th", "blockquote", "pre", "caption")
                                  or re.match("h[1-6]$", top)):
                self.flush()
            hidden = self.stack.pop()[4]
            if not self.skip:
                self.closed(top)
            if hidden and self.skip:
                self.skip -= 1
            if top == tag:
                break

    def closed(self, tag):
        if re.match("h[1-6]$", tag):
            self.level = 0
        elif tag == "pre":
            self.pre = max(0, self.pre - 1)
        elif tag == "blockquote":
            self.quotes = max(0, self.quotes - 1)
        elif tag in ("ul", "ol"):
            self.item = None
            if self.lists:
                self.lists.pop()
        elif tag == "table":
            self.tables = max(0, self.tables - 1)
            if not self.tables:
                self.b.block(None)
                self.b.out.pop()
        elif self.tables == 1 and tag in ("td", "th"):
            self.b.end_cell()
        elif self.tables == 1 and tag == "tr":
            self.b.end_row()

    def add(self, text):
        marks = "".join(sorted(set("".join(e[1] for e in self.stack))))
        link = next((e[2] for e in reversed(self.stack) if e[2]), None)
        self.spans.append((text, marks.replace("u", "") if link else marks, link))

    def handle_data(self, text):
        if self.in_title:
            self.title += text
        if self.skip or not text:
            return
        if not self.pre:
            text = re.sub(r"[ \t\r\n\f]+", " ", text)
            if text.startswith(" ") and (not self.spans or self.spans[-1][0].endswith((" ", "\n"))):
                text = text[1:]
        if text:
            self.add(text.replace("\xa0", " ") if not self.pre else text.replace("\r\n", "\n"))


def read(data):
    """(blocks, title, names of what is lost)"""
    page = _Page()
    page.feed(text_of(data))
    page.close()
    page.flush()
    return page.b.done(), re.sub(r"\s+", " ", page.title).strip(), [_("pictures")] if page.pictures else []


# ================================================================ tables
class _Tables(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.tables = []            # [name, [[(text, attributes, css, is it a heading)]]]
        self.depth, self.cell, self.skip = 0, None, 0
        self.name, self.heading = "", False
        self.title, self.in_title = "", False
        self.classes, self.in_style = {}, False
        self.names = []             # sheets of a workbook that Excel has saved as a page
        self.last = ""

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        self.last = tag
        if tag == "title":
            self.in_title = True
        elif tag == "style":
            self.in_style = True
        elif tag in ("script", "noscript"):
            self.skip += 1
        elif tag in ("h1", "h2", "h3", "h4", "caption") and self.cell is None:
            self.heading, self.name = True, ""
        elif tag == "table":
            self.depth += 1
            if self.depth == 1:
                self.tables.append([self.name.strip(), []])
        elif self.depth == 1 and tag == "tr":
            self.end_cell()
            self.tables[-1][1].append([])
        elif self.depth == 1 and tag in ("td", "th"):
            self.end_cell()
            css = dict(self.classes.get("td", {}))
            for name in (attrs.get("class") or "").split():
                css.update(self.classes.get("." + name.lower(), {}))
            css.update(_css(attrs))
            m = re.search(r"mso-number-format\s*:\s*(\"(?:\\.|[^\"])*\"|'[^']*'|[^;]*)", attrs.get("style") or "", re.I)
            if m:
                css["mso-number-format"] = m.group(1)
            self.cell = [[], attrs, css, tag == "th"]
        elif self.cell is not None and tag in ("br", "p", "div", "tr") and self.cell[0]:
            self.cell[0].append("\n")
        elif self.cell is not None and tag in ("b", "strong") and not "".join(self.cell[0]).strip():
            self.cell[2].setdefault("font-weight", "bold")

    def end_cell(self):
        if self.cell is not None:
            text = re.sub(r" *\n *", "\n", re.sub(r"[ \t\r\f\xa0]+", " ", "".join(self.cell[0]))).strip()
            rows = self.tables[-1][1]
            if not rows:
                rows.append([])
            rows[-1].append((text,) + tuple(self.cell[1:]))
            self.cell = None

    def handle_endtag(self, tag):
        if tag == "title":
            self.in_title = False
        elif tag == "style":
            self.in_style = False
        elif tag in ("script", "noscript"):
            self.skip = max(0, self.skip - 1)
        elif tag in ("h1", "h2", "h3", "h4", "caption"):
            if tag == "caption" and self.depth == 1:
                self.tables[-1][0] = self.name.strip()
            self.heading = False
        elif tag == "table" and self.depth:
            if self.depth == 1:
                self.end_cell()
                self.name = ""
            self.depth -= 1
        elif self.depth == 1 and tag in ("td", "th", "tr"):
            self.end_cell()

    def handle_comment(self, text):
        if self.in_style:
            self.handle_data(text)
        self.names += re.findall(r"<x:Name>([^<]*)</x:Name>", text)

    def handle_data(self, text):
        if self.in_style:
            for names, body in re.findall(r"([^{}]+)\{([^{}]*)\}", text):
                css = _css({"style": body})
                m = re.search(r"mso-number-format\s*:\s*(\"(?:\\.|[^\"])*\"|'[^']*'|[^;]*)", body, re.I)
                if m:
                    css["mso-number-format"] = m.group(1)
                for name in names.split(","):
                    self.classes.setdefault(name.strip().lower().lstrip("\n"), {}).update(css)
        elif self.in_title:
            self.title += text
        elif self.last == "x:name" and self.cell is None:
            self.names.append(text.strip())
        elif self.heading:
            self.name += text
        elif self.cell is not None and not self.skip:
            self.cell[0].append(re.sub(r"[ \t\r\n]+", " ", text))


_FORMATS = {"general": None, "standard": "#,##0.00", "fixed": "0.00", "percent": "0.00%", "scientific": "0.00E+00",
            "short date": "dd/mm/yyyy", "medium date": "dd-mmm-yy", "long date": "d mmmm yyyy", "general date": "dd/mm/yyyy hh:mm",
            "short time": "hh:mm", "medium time": "hh:mm AM/PM", "long time": "hh:mm:ss", "currency": "#,##0.00"}


def _number_format(text):
    if not text:
        return None
    text = text.strip().strip("\"'")
    text = re.sub(r"\\([0-9a-fA-F]{4}) ?", lambda m: chr(int(m.group(1), 16)), text)
    text = re.sub(r"\\(.)", lambda m: m.group(1) if m.group(1) in "\"'\\;@#" else m.group(0), text) if "\\" in text else text
    return _FORMATS.get(text.lower(), text) or None


def load_tables(book, data):
    """Every table of the page becomes a sheet."""
    from .formula import ERRORS, MAX_COLS, MAX_ROWS
    from .sheet import PLAIN, Cell, Sheet
    from .sheetio import _hue, csv_cell
    page = _Tables()
    page.feed(text_of(data))
    page.close()
    page.end_cell() if page.depth else None
    tables = [t for t in page.tables if any(cell[0] for row in t[1] for cell in row)]
    if not tables:
        raise FormatError(_("There are no tables in this file"))
    sheets, used = [], set()
    for n, (name, rows) in enumerate(tables):
        if not name and len(tables) == 1:
            name = page.names[0] if len(page.names) == 1 else page.title
        elif not name and len(page.names) == len(tables):
            name = page.names[n]
        name = re.sub(r"[\[\]:*?/\\]|\s+", " ", name or "").strip()[:28] or _("Sheet%d") % (n + 1)
        base, k = name, 2
        while name.lower() in used:
            name, k = "%s %d" % (base, k), k + 1
        used.add(name.lower())
        s = Sheet(name)
        sheets.append(s)
        taken = set()
        wide = {}
        for r, row in enumerate(rows[:MAX_ROWS]):
            c = 0
            for text, attrs, css, head in row:
                while (r, c) in taken:
                    c += 1
                if c >= MAX_COLS:
                    break

                def many(key, most):
                    v = (attrs.get(key) or "1").strip()
                    return max(1, min(int(v), most)) if v.isdigit() else 1
                w, h = many("colspan", MAX_COLS - c), many("rowspan", len(rows) - r)
                if w > 1 or h > 1:
                    taken.update((i, j) for i in range(r, r + h) for j in range(c, c + w))
                    s.merges += ((r, c, r + h - 1, c + w - 1),)
                fmt = _number_format(css.get("mso-number-format"))
                raw = attrs.get("x:num")
                as_text = fmt == "@" or "x:str" in attrs or (attrs.get("data-type") or attrs.get("t") or "") in ("s", "string")
                if raw is None and "sdval" in attrs:            # LibreOffice
                    raw = attrs["sdval"]
                cell = Cell(None)
                if raw:
                    try:
                        cell = Cell(float(raw))
                    except ValueError:
                        cell = csv_cell(text)
                elif text in ERRORS:
                    cell = Cell(ERRORS[text])
                elif as_text:
                    cell = Cell(text or None, text=text.startswith("="))
                elif text:
                    cell = csv_cell(text)
                if isinstance(cell.v, float) and cell.v == int(cell.v) and abs(cell.v) < 1e15:
                    cell = Cell(int(cell.v), cell.style)
                back = css.get("background-color") or css.get("background") or attrs.get("bgcolor") or ""
                m, k = re.search(r"#([0-9a-fA-F]{6})", back), re.search(r"#([0-9a-fA-F]{6})", css.get("color", ""))
                style = cell.style._replace(
                    bold=head or _bold(css.get("font-weight", "")), italic=css.get("font-style") == "italic",
                    underline="underline" in css.get("text-decoration", ""), align=_side(attrs, css) or ("c" if head else None),
                    fill=_hue(m.group(1), True) if m else None, color=_hue(k.group(1), False) if k else None)
                if fmt and fmt != "@":
                    style = style._replace(fmt=fmt)
                cell = Cell(cell.v, style if text or style.fill else PLAIN, cell.text)
                if cell.v is not None or cell.style != PLAIN:
                    s.cells[r, c] = cell
                    if w == 1 and cell.v is not None:
                        wide[c] = max(wide.get(c, 0), max(map(len, text.split("\n"))))
                c += w
        for c, w in wide.items():
            s.widths[c] = max(6, min(w + 2, 50))
    book.sheets, book.active = tuple(sheets), 0
    return []
