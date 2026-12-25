"""Slides: presentations with a full-screen show."""

import curses
import os
import time

from ded.i18n import N_, _
from ded.textutil import display_width
from ded.ui import clip

from . import markup
from .base import FormatError, OfficeApp, readable
from .deck import COLUMNS, THEMES, Deck, Slide, chunks, from_markdown, picture_size, theme_names, to_markdown
from .markup import plain
from .picture import dots
from .widgets import CLICK, TextArea, pad

LIST, TITLE, BODY, NOTES = range(4)
_LETTERS = {"b": curses.A_BOLD, "u": curses.A_UNDERLINE, "i": getattr(curses, "A_ITALIC", 0)}


# ================================================================ a slide as lines of the screen
def wrap_spans(spans, width):
    """[(text, marks, link)] -> lines of [(text, marks)] that are not wider."""
    lines, cur, used = [], [], 0
    width = max(1, width)

    def end():
        nonlocal cur, used
        while cur and not cur[-1][0].strip(" "):
            cur.pop()
        lines.append(cur)
        cur, used = [], 0
    for text, marks, link in spans:
        marks += "l" if link else ""
        for n, part in enumerate(text.split("\n")):
            if n:
                end()
            for word in _words(part):
                w = display_width(word)
                if used + w > width and word != " " and used:
                    end()
                while w > width:            # a word longer than the line
                    piece = clip_exact(word, width)
                    cur.append((piece, marks))
                    end()
                    word = word[len(piece):]
                    w = display_width(word)
                if word and (used or word != " "):
                    cur.append((word, marks))
                    used += w
    end()
    return lines


def _words(text):
    out, cur = [], ""
    for ch in text.replace("\t", "    "):
        if ch == " ":
            if cur:
                out.append(cur)
            out.append(" ")
            cur = ""
        else:
            cur += ch
    return out + ([cur] if cur else [])


def clip_exact(text, width):
    n = 1
    while n < len(text) and display_width(text[:n + 1]) <= width:
        n += 1
    return text[:n]


def lay_out(deck, body, width, loose=True, center=False):
    """The text of a slide as rows: a row is [(text, marks)], marks also: a - accent, h - table head,
    or ("dots", rows) for a picture."""
    out = []

    def gap():
        if out and out[-1] != []:
            out.append([])
    for part in chunks(body):
        if part[0] == "text":
            before = None
            for b in part[1]:
                kind = b[0]
                if loose or before != kind or kind == "h":
                    gap()
                before = kind
                if kind == "li":
                    left = "   " * b[1] + ("•–▪"[b[1] % 3] if b[2] is None else "%d." % b[2]) + " "
                    for i, ln in enumerate(wrap_spans(b[3], width - len(left))):
                        out.append([(left, "a") if i == 0 else (" " * len(left), "")] + ln)
                elif kind == "h":
                    out += [[(t, m + "ab") for t, m in ln] for ln in wrap_spans(b[2], width)]
                elif kind == "q":
                    out += [[("▌ ", "a")] + [(t, m + "i") for t, m in ln] for ln in wrap_spans(b[1], width - 2)]
                elif kind == "p":
                    for ln in wrap_spans(b[2], width):
                        room = width - sum(display_width(t) for t, _m in ln)
                        left = room // 2 if center or b[1] == "c" else room if b[1] == "r" else 0
                        out.append(([(" " * left, "")] if left > 0 else []) + ln)
        elif part[0] == "code":
            gap()
            w = min(width, max([display_width(t) for t in part[1]] or [0]) + 2)
            out += [[(pad(" " + ln.replace("\t", "    "), w), "c")] for ln in part[1]]
        elif part[0] == "table":
            gap()
            out += _table_rows(part[1], width)
        else:
            gap()
            out += _picture_rows(deck, part, width)
    while out and out[-1] == []:
        out.pop()
    return out


def _table_rows(block, width):
    rows, align = block[1], block[2]
    n = len(align)
    widths = [max([display_width(plain(r[k])) for r in rows] + [3]) for k in range(n)]
    while sum(widths) + 3 * n + 1 > width and max(widths) > 3:
        widths[widths.index(max(widths))] -= 1

    def rule(a, b, c):
        return [(a + b.join("─" * (w + 2) for w in widths) + c, "g")]
    out = [rule("┌", "┬", "┐")]
    for i, r in enumerate(rows):
        cells = [wrap_spans(c, w) for c, w in zip(r, widths)]
        for k in range(max(map(len, cells))):
            row = []
            for j, c in enumerate(cells):
                ln = c[k] if k < len(c) else []
                room = widths[j] - sum(display_width(t) for t, _m in ln)
                left = room if align[j] == "r" else room // 2 if align[j] == "c" else 0
                row += [("│", "g"), (" " * (left + 1), "")] + [(t, m + ("ab" if i == 0 else "")) for t, m in ln]
                row.append((" " * (room - left + 1), ""))
            out.append(row + [("│", "g")])
        if i == 0 and len(rows) > 1:
            out.append(rule("├", "┼", "┤"))
    return out + [rule("└", "┴", "┘")]


def _picture_rows(deck, part, width):
    data = deck.picture(part[2])
    size = picture_size(data) if data else None
    name = part[1] or os.path.basename(part[2])
    if size and size[0] and size[1]:
        w = max(4, min(width, 72, size[0]))
        h = max(1, round(w * size[1] / size[0] / 2))
        if h > 22:
            w, h = max(2, w * 22 // h), 22
        rows = dots(data, w, h * 2)
        if rows:
            return [("dots", rows[i * 2], rows[i * 2 + 1]) for i in range(h)]
    text, w = clip(" " + (name if data else _("%s - no such picture") % name) + " ", max(4, width - 2))
    return [[("┌" + "─" * w + "┐", "g")], [("│", "g"), (text, "i"), ("│", "g")], [("└" + "─" * w + "┘", "g")]]


class Slides(OfficeApp):
    NAME = "slides"
    TITLE = N_("Slides")
    DOC = Deck
    OPEN = (".pptx", ".ppsx", ".potx", ".pptm", ".odp")
    SAVE = ((".pptx", "PowerPoint"), (".md", "Markdown"))
    FKEYS = [("1", N_("Help"), "help"), ("2", N_("Save"), "save"), ("3", N_("Open"), "open"),
             ("4", N_("Layout"), "cover"), ("5", N_("Show"), "show"), ("6", N_("Window"), "next_doc"),
             ("7", N_("Search"), "find"), ("8", N_("Delete"), "delete"), ("9", N_("Slide"), "new_slide"),
             ("10", N_("Menu"), "menu")]
    KEYS = {"F4": "cover", "F5": "show", "S-F5": "show_start", "F8": "delete", "F9": "new_slide", "C-d": "duplicate",
            "C-b": "bold", "C-PgUp": "prev_slide", "C-PgDn": "next_slide", "M-PgUp": "prev_slide",
            "M-PgDn": "next_slide", "M-Right": "indent", "M-Left": "outdent", "S-F9": "theme_deck", "C-g": "goto",
            "C-u": "underline", "C-t": "italic", "S-F4": "to_text"}
    MENU_ALT = ["f", "e", "s", "i", "o", "v", "w", "h"]

    def __init__(self, office):
        super().__init__(office)
        self.pane = TITLE
        self.areas = {TITLE: TextArea(), BODY: TextArea(), NOTES: TextArea()}
        self.shown = None           # (document, slide number) that the fields hold
        self.preview = True
        self.zones = {}
        self.list_top = 0

    # ================================================================ menus
    def all_menus(self):
        return [
            self.file_menu((_("Add slides from &Markdown..."), "", "import"),
                           (_("&Export to HTML, PDF, Markdown..."), "", "export"),
                           (_("Open in the &text editor"), "S-F4", "to_text")),
            (_("&Edit"), [
                (_("&Undo"), "C-z", "undo"), (_("&Redo"), "C-y", "redo"), None,
                (_("Cu&t"), "C-x", "cut"), (_("&Copy"), "C-c", "copy"), (_("&Paste"), "C-v", "paste"), None,
                (_("&Find text..."), "F7", "find"), (_("Find &next"), "S-F7", "find_next"),
                (_("&Go to slide..."), "C-g", "goto")]),
            (_("S&lide"), [
                (_("&New slide"), "F9", "new_slide"), (_("&Duplicate"), "C-d", "duplicate"),
                (_("De&lete"), "F8", "delete"), None,
                (_("Move &up"), "M-Up", "slide_up"), (_("Move d&own"), "M-Down", "slide_down"), None,
                (_("&Title slide"), "F4", "cover"), (_("&Hide in the show"), "", "hide"),
                (_("&Split a long slide"), "", "split")]),
            (_("I&nsert"), [
                (_("&Picture..."), "", "picture"), (_("&Table..."), "", "table"),
                (_("Two &columns"), "", "columns"), (_("&Link..."), "", "link"), (_("Code &block"), "", "code")]),
            (_("F&ormat"), [
                (_("&Bold"), "C-b", "bold"), (_("&Italic"), "C-t", "italic"), (_("&Underline"), "C-u", "underline"),
                (_("&Strikeout"), "", "strike"), None,
                (_("&List"), "", "list"), (_("&Numbered list"), "", "numbers"),
                (_("&Deeper"), "M-Right", "indent"), (_("Less dee&p"), "M-Left", "outdent"), None,
                (_("&Colors of the slides..."), "S-F9", "theme_deck")]),
            (_("&View"), [
                (_("&Show from this slide"), "F5", "show"), (_("Show from the &beginning"), "S-F5", "show_start"),
                (_("&Preview beside the text"), "", "preview"), None] + self.view_items()),
            self.window_menu(),
            self.help_menu(),
        ]

    def checked(self):
        s = self.doc.slide if self.doc else Slide()
        return {"cover": s.cover, "hide": s.hidden, "preview": self.preview}

    # ================================================================ fields and the document
    def _load(self):
        """Put the slide into the fields if they hold something else."""
        d = self.doc
        s = d.slide
        fresh = self.shown != (d, d.at)
        for pane, text in ((TITLE, s.title), (BODY, s.body), (NOTES, s.notes)):
            a = self.areas[pane]
            if fresh:
                a.set(text)
                a.r = a.c = a.top = 0
                if pane == TITLE:
                    a.end()
            elif a.text != text:
                a.set(text)
        self.shown = d, d.at

    def _store_fields(self, kind="edit"):
        d = self.doc
        with d.edit(kind):
            d.change(title=self.areas[TITLE].text.replace("\n", " "), body=self.areas[BODY].text,
                     notes=self.areas[NOTES].text)

    @property
    def area(self):
        return self.areas.get(self.pane)

    # ================================================================ drawing
    def draw_body(self, y, h, W):
        if self.doc is None:            # while the first file is being opened
            for i in range(h):
                self.ui.fill(y + i, 0, W, self.pal["text"])
            return None
        self._load()
        p, ui, d = self.pal, self.ui, self.doc
        lw = max(16, min(34, W // 4))
        self._draw_list(y, h, lw)
        x, w = lw + 1, W - lw - 1
        for i in range(h):
            ui.fill(y + i, x, w, p["text"])
            ui.put(y + i, lw, "│", p["linenum"])
        side = self.preview and w >= 96
        nh = max(1, min(6, h // 5))
        self.zones = {}
        cursor = None
        fw = w // 2 if side else w
        spots = [(TITLE, y, 1, _("Title")), (BODY, y + 2, h - nh - 4, _("Text")), (NOTES, y + h - nh, nh, _("Notes for the speaker"))]
        for pane, yy, hh, name in spots:
            on = self.pane == pane
            if pane == TITLE:
                cap = " %s: " % name
                ui.put(yy, x, cap, p["tab_mod"] if on else p["tabs"])
                fx, fwd = x + display_width(cap), fw - display_width(cap) - 1
                ui.put(yy + 1, x, "─" * fw, p["linenum"])
            else:
                fx, fwd = x + 1, fw - 2
                if pane == NOTES:
                    ui.put(yy - 1, x, "─" * fw, p["linenum"])
                    ui.put(yy - 1, x + 2, " %s " % name, p["tab_mod"] if on else p["linenum_cur"])
            if hh < 1:
                continue
            style = self._line_style if pane == BODY else None
            c = self.areas[pane].draw(ui, yy, fx, hh, fwd, p["syn_tag"] if pane == TITLE else p["text"], on, style)
            self.zones[pane] = yy, fx, hh, fwd
            cursor = c or cursor
        if d.slide == Slide(cover=True) and len(d.slides) == 1 and self.pane != BODY:
            hints = _("Type the title, Enter goes on to the text.\nF9 - next slide, F5 - show, Tab - next field.").split("\n")
            for i, t in enumerate(hints[:max(0, h - nh - 6)]):
                ui.put(y + 3 + i, x + 1, t, p.mix("gray"), fw - 2)
        if side:
            px, pw = x + fw, w - fw
            for i in range(h):
                ui.put(y + i, px, "│", p["linenum"])
            ph = min(h, max(8, (pw - 1) * 9 // 32))
            self.paint(d, d.slide, y + (h - ph) // 2, px + 1, ph, pw - 1, small=True)
        return cursor

    def _line_style(self, r):
        lines = self.areas[BODY].lines
        s = lines[r].strip()
        if sum(1 for ln in lines[:r + 1] if ln.lstrip().startswith("```")) % 2 or s.startswith("```"):
            return self.pal["syn_str"]
        if s.startswith("#"):
            return self.pal["syn_tag"]
        if s == COLUMNS or s.startswith("!["):
            return self.pal["syn_num"]
        return None

    def _draw_list(self, y, h, w):
        p, ui, d = self.pal, self.ui, self.doc
        self.list_top = min(self.list_top, max(0, len(d.slides) - h))
        if d.at < self.list_top:
            self.list_top = d.at
        elif d.at >= self.list_top + h:
            self.list_top = d.at - h + 1
        for i in range(h):
            n = self.list_top + i
            if n >= len(d.slides):
                ui.fill(y + i, 0, w, p["tabs"])
                continue
            s = d.slides[n]
            on = n == d.at
            a = p["list_sel"] if on and self.pane == LIST else p["tab_active"] if on else p["tabs"]
            ui.fill(y + i, 0, w, a)
            name = plain(markup.parse_inline(s.title)) or s.body.strip().split("\n")[0].lstrip("#-*• ") or _("(no title)")
            mark = "×" if s.hidden else "■" if s.cover else " "
            ui.put(y + i, 0, "%3d%s%s" % (n + 1, mark, name), a, w)
        if len(d.slides) > h:
            ui._scrollbar(y, w - 1, h, self.list_top, len(d.slides))

    def status_parts(self):
        d = self.doc
        if d is None:
            return []
        return [(" %s " % _("Slide %d of %d") % (d.at + 1, len(d.slides)), "status_hi"),
                (" %s " % theme_names()[d.theme], "status")]

    # ---------------------------------------------------------------- the slide itself
    def paint(self, deck, slide, y, x, h, w, small=False, top=0):
        """Draw a slide in this box. Return how many rows of the text did not fit below."""
        ui = self.ui
        bg, fg, title, accent = THEMES[deck.theme]
        base = self.pal.rgb(fg, bg)
        for i in range(h):
            ui.fill(y + i, x, w, base)

        def attr(marks):
            a = self.pal.rgb(accent if "a" in marks or "l" in marks else fg, bg)
            for m, v in _LETTERS.items():
                a |= v if m in marks else 0
            a |= curses.A_UNDERLINE if "l" in marks else 0
            a |= curses.A_DIM if "g" in marks else 0
            if "s" in marks:
                a |= curses.A_DIM
            return a | (curses.A_REVERSE if "c" in marks else 0)

        def row(yy, xx, parts, ww):
            if parts and parts[0] == "dots":
                for k, (a, b) in enumerate(zip(parts[1][:ww], parts[2])):
                    a, b = ("%02X%02X%02X" % c[:3] if c[3] else bg for c in (a, b))
                    ui.put(yy, xx + k, "▀", self.pal.rgb(a, b))
                return
            for t, m in parts:
                if ww <= 0:
                    break
                n = ui.put(yy, xx, t, attr(m), ww)
                xx, ww = xx + n, ww - n
        side = max(1, min(w // 12, 12)) if small else max(2, (w - 110) // 2, w // 12)
        ww = w - 2 * side
        head = wrap_spans(markup.parse_inline(slide.title), ww) if slide.title else []
        ink = self.pal.rgb(title, bg) | curses.A_BOLD
        cols = slide.columns()
        gap = 4 if len(cols) > 1 else 0
        cw = (ww - gap) // len(cols)
        for loose in (True, False):
            rows = [lay_out(deck, c, cw, loose, slide.cover) for c in cols]
            tall = max(map(len, rows))
            room = h - len(head) - (4 if h > 12 else 2)
            if tall <= room:
                break
        if slide.cover:
            yy = y + max(0, (h - len(head) - tall - 2) // 2) if top == 0 else y
        else:
            yy = y + (1 if h > 12 else 0)
        for ln in head:
            t = "".join(t for t, _m in ln)
            if yy < y + h:
                ui.put(yy, x + side + (max(0, (ww - display_width(t)) // 2) if slide.cover else 0), t, ink, ww)
            yy += 1
        if head and yy < y + h:
            n = min(ww, max(8, max(display_width("".join(t for t, _m in ln)) for ln in head)))
            ui.put(yy, x + side + ((ww - n) // 2 if slide.cover else 0), "━" * n, self.pal.rgb(accent, bg))
            yy += 1
            yy += 1 if h > 12 else 0
        room = max(0, y + h - yy)
        for k, r in enumerate(rows):
            for i, parts in enumerate(r[top:top + room]):
                row(yy + i, x + side + k * (cw + gap), parts, cw)
        return max(0, tall - top - room)

    # ================================================================ the show
    def cmd_show_start(self):
        self.show(0)

    def cmd_show(self):
        self.show(self.doc.at)

    def show(self, at):
        d = self.doc
        order = [i for i, s in enumerate(d.slides) if not s.hidden or i == at]
        if at not in order:
            at = order[0]
        pos, top, blank, notes, clock, number = order.index(at), 0, None, False, False, ""
        begin = time.monotonic()
        while True:
            H, W = self.scr.getmaxyx()
            if pos >= len(order):
                blank = "end"
            self.scr.erase()
            left = 0
            if blank:
                for i in range(H):
                    self.ui.fill(i, 0, W, self.pal.rgb("888888", "000000"))
                if blank == "end":
                    t = _("End of the show. Esc - back")
                    self.ui.put(H // 2, max(0, (W - display_width(t)) // 2), t, self.pal.rgb("888888", "000000"))
            else:
                s = d.slides[order[pos]]
                nh = max(3, H // 4) if notes else 0
                left = self.paint(d, s, 0, 0, H - 1 - nh, W, top=top)
                bg, fg, _t, accent = THEMES[d.theme]
                self.ui.fill(H - 1 - nh, 0, W, self.pal.rgb(fg, bg))
                done = W * (pos + 1) // len(order)
                info = number + " " if number else ""
                if clock:
                    n = int(time.monotonic() - begin)
                    info += "%s  %d:%02d  " % (time.strftime("%H:%M"), n // 60, n % 60)
                info += ("▼ " if left else "") + "%d/%d " % (pos + 1, len(order))
                self.ui.put(H - 1 - nh, 0, "▂" * min(done, max(0, W - display_width(info) - 1)), self.pal.rgb(accent, bg))
                self.ui.put(H - 1 - nh, max(0, W - display_width(info)), info, self.pal.rgb(fg, bg) | curses.A_DIM)
                if notes:
                    a = self.pal["dialog"]
                    text = [ln for p in (s.notes or _("No notes for this slide")).split("\n")
                            for ln in wrap_spans([(p, "", None)], W - 2)]
                    for i in range(nh):
                        self.ui.fill(H - nh + i, 0, W, a)
                        if i < len(text):
                            self.ui.put(H - nh + i, 1, "".join(t for t, _m in text[i]), a, W - 2)
            self.ui.refresh(None)
            k = self.keys.read(1000 if clock else 60000)
            if k is None:
                continue
            if isinstance(k, tuple):
                continue
            if k == "Resize":
                curses.update_lines_cols()
                continue
            step = 0
            if k == "Mouse":
                from ded.keys import BUTTON5, read_mouse
                try:
                    _id, _x, _y, _z, bs = read_mouse()
                except curses.error:
                    continue
                step = -1 if bs & curses.BUTTON4_PRESSED or bs & curses.BUTTON3_PRESSED else 1 if bs & (CLICK | BUTTON5) else 0
            elif k in ("Esc", "q", "Q", "й", "F10", "C-c"):
                break
            elif k in ("Right", " ", "PgDn", "Down", "Enter", "n", "N"):
                if k == "Enter" and number:
                    n = int(number)
                    pos = min(range(len(order)), key=lambda i: abs(order[i] + 1 - n))
                    top, blank, number = 0, None, ""
                    continue
                step = 1
            elif k in ("Left", "PgUp", "Up", "Backspace", "p", "P"):
                step = -1
            elif k == "Home":
                pos, top, blank = 0, 0, None
            elif k == "End":
                pos, top, blank = len(order) - 1, 0, None
            elif k in ("b", "B", "и", "И", "."):
                blank = None if blank else "black"
                if pos >= len(order):
                    pos = len(order) - 1
                continue
            elif k in ("t", "T", "е", "Е"):
                clock = not clock
            elif k in ("s", "S", "ы", "Ы", "Tab"):
                notes = not notes
            elif isinstance(k, str) and k.isdigit() and len(k) == 1:
                number = (number + k)[-4:]
                continue
            elif k in ("F1", "?", "h"):
                self.ui.view_text(_("Keys of the show"), _(
                    "Right, Space, PgDn, click   next\nLeft, Backspace, PgUp       previous\n"
                    "Home, End                   first, last\nnumber and Enter            go to the slide\n"
                    "S or Tab                    notes for the speaker\nT                           clock and time of the show\n"
                    "B                           black screen\nEsc                         end"))
            number = ""
            if step and blank:
                if blank == "end":
                    if step > 0:
                        break
                    pos = len(order) - 1
                blank = None
            elif step > 0 and left:
                top += max(1, H // 2)
            elif step > 0:
                pos, top = pos + 1, 0
            elif step < 0:
                pos, top = (pos, max(0, top - max(1, H // 2))) if top else (max(0, pos - 1), 0)
        d.at = order[min(pos, len(order) - 1)]
        self.scr.clear()

    # ================================================================ keys
    MOVES = set(TextArea.MOVES) | {"S-" + m for m in TextArea.MOVES}

    def on_key(self, k):
        self._load()
        d = self.doc
        if k == "Tab":
            self.pane = (self.pane + 1) % 4
            return True
        if k == "S-Tab":
            self.pane = (self.pane - 1) % 4
            return True
        if self.pane == LIST:
            return self._list_key(k)
        a = self.area
        if k == "Esc":
            if a.selection():
                a.anchor = None
            else:
                self.pane = LIST
            return True
        if self.pane == TITLE:
            if k in ("Enter", "Down"):
                self.pane = BODY
                return True
            if k in ("Up", "PgUp", "PgDn"):
                d.at = max(0, min(len(d.slides) - 1, d.at + (1 if k == "PgDn" else -1)))
                return True
            if isinstance(k, tuple):
                k = (k[0], k[1].strip().replace("\n", " "))
        elif k == "Up" and a._row_of(a._rows()) == 0:
            self.pane = TITLE if self.pane == BODY else BODY
            return True
        elif k == "Down" and self.pane == BODY and a._row_of(a._rows()) == len(a._rows()) - 1:
            self.pane = NOTES
            return True
        elif k == "Enter" and self.pane == BODY and not a.selection():
            return self._new_line(a)
        if not (isinstance(k, tuple) or k in self.MOVES or k in ("Enter", "Backspace", "Del", "C-a", "C-k", "M-Up", "M-Down")
                or len(k) == 1):
            return False
        a.handle(k)
        self._store_fields("type%d" % self.pane if isinstance(k, str) and len(k) == 1 else "edit")
        return True

    def _new_line(self, a):
        """Enter in a list begins the next item; in an empty item it ends the list."""
        line = a.lines[a.r]
        m = markup._ITEM.match(line)
        inside = sum(1 for ln in a.lines[:a.r] if ln.lstrip().startswith("```")) % 2
        if not m or inside or a.c < len(line) - len(line.lstrip()):
            a.handle("Enter")
        elif not line[_item_width(line):].strip():
            a.lines[a.r:a.r + 1] = ["", ""]     # an empty line, or the text would belong to the item above
            a.r, a.c = a.r + 1, 0
        else:
            head = line[:_item_width(line)]
            num = head.strip().rstrip(".)")
            if num.isdigit():
                head = head.replace(num, str(int(num) + 1), 1)
            a.insert("\n" + head)
        self._store_fields()
        return True

    def _list_key(self, k):
        d = self.doc
        last = len(d.slides) - 1
        step = {"Up": -1, "Down": 1, "PgUp": -self.h0, "PgDn": self.h0, "Home": -last, "End": last}.get(k)
        if step is not None:
            d.at = max(0, min(last, d.at + step))
        elif k in ("Enter", "Right"):
            self.pane = TITLE
        elif k in ("M-Up", "M-Down"):
            self._move(-1 if k == "M-Up" else 1)
        elif k == "Del":
            self.cmd_delete()
        elif k == "Ins":
            self.cmd_new_slide()
        elif isinstance(k, str) and len(k) == 1 and k.isprintable():
            self.pane = TITLE
            return self.on_key(k)
        else:
            return False
        return True

    def on_click(self, y, x, bs):
        if not bs & CLICK or not self.y0 <= y < self.y0 + self.h0:
            return
        if x < max(16, min(34, self.scr.getmaxyx()[1] // 4)):
            n = self.list_top + y - self.y0
            if n < len(self.doc.slides):
                self.doc.at, self.pane = n, LIST
                if bs & curses.BUTTON1_DOUBLE_CLICKED:
                    self.pane = TITLE
            return
        for pane, (yy, xx, h, w) in self.zones.items():
            if yy <= y < yy + h and xx <= x < xx + w:
                self.pane = pane
                self.areas[pane].click(y - yy, x - xx)

    def on_wheel(self, step, y, x):
        self.doc.at = max(0, min(len(self.doc.slides) - 1, self.doc.at + step))

    # ================================================================ slides
    def cmd_new_slide(self):
        d = self.doc
        with d.edit():
            d.insert(d.at + 1, Slide())
        self.pane = TITLE

    def cmd_duplicate(self):
        d = self.doc
        with d.edit():
            d.insert(d.at + 1, d.slide)

    def cmd_delete(self):
        d = self.doc
        with d.edit():
            d.delete(d.at)
        self.message(_("The slide is deleted. C-z - undo"))

    def _move(self, step):
        with self.doc.edit():
            self.doc.move(step)

    def cmd_slide_up(self):
        self._move(-1)

    def cmd_slide_down(self):
        self._move(1)

    def cmd_prev_slide(self):
        self.doc.at = max(0, self.doc.at - 1)

    def cmd_next_slide(self):
        self.doc.at = min(len(self.doc.slides) - 1, self.doc.at + 1)

    def cmd_cover(self):
        with self.doc.edit():
            self.doc.change(cover=not self.doc.slide.cover)
        self.message(_("Title slide") if self.doc.slide.cover else _("Slide with text"))

    def cmd_hide(self):
        with self.doc.edit():
            self.doc.change(hidden=not self.doc.slide.hidden)

    def cmd_split(self):
        """Half of the paragraphs go to a new slide."""
        d = self.doc
        s = d.slide
        blocks = [b for b in markup.parse(s.body)]
        if len(blocks) < 2 or COLUMNS in s.body or "![" in s.body:
            return self.message(_("There is nothing to split"))
        half = (len(blocks) + 1) // 2
        while half < len(blocks) - 1 and blocks[half][0] == "li" and blocks[half][1]:
            half += 1
        with d.edit():
            d.change(body=markup.show(blocks[:half]).strip("\n"))
            d.insert(d.at + 1, s.copy(body=markup.show(blocks[half:]).strip("\n"), notes=""))

    def cmd_goto(self):
        d = self.doc
        n = self._ask_int(_("Go to slide"), _("&Number:"), d.at + 1, 1, len(d.slides))
        if n:
            d.at = n - 1

    def cmd_preview(self):
        self.preview = not self.preview
        if self.preview and self.scr.getmaxyx()[1] < 130:
            self.message(_("The preview needs a window at least 130 columns wide"))

    def cmd_theme_deck(self):
        d = self.doc
        names = list(THEMES)
        i = self.ui.choose(_("Colors of the slides"), [theme_names()[n] for n in names], names.index(d.theme))
        if i is not None:
            with d.edit():
                d.assign(d, "theme", names[i])

    # ================================================================ text
    def _in_text(self):
        """The field where text can be formatted."""
        self._load()
        if self.pane in (LIST, NOTES):
            self.pane = BODY
        return self.area

    def _mark(self, sign, end=None):
        end = end or sign
        a = self._in_text()
        text = a.selected()
        if text and "\n" not in text:
            whole = text.startswith(sign) and text.endswith(end) and len(text) > len(sign + end)
            a.insert(text[len(sign):-len(end)] if whole else sign + text + end)
        elif not text:
            a.insert(sign + end)
            a.c -= len(end)
        else:
            a.insert("\n".join(sign + t + end if t.strip() else t for t in text.split("\n")))
        self._store_fields()

    def cmd_bold(self):
        self._mark("**")

    def cmd_italic(self):
        self._mark("*")

    def cmd_underline(self):
        self._mark("<u>", "</u>")

    def cmd_strike(self):
        self._mark("~~")

    def _each_line(self, change):
        self.pane = BODY
        self._load()
        a = self.area
        s = a.selection()
        r1, r2 = (s[0][0], s[1][0]) if s else (a.r, a.r)
        n = 0
        for r in range(r1, r2 + 1):
            if a.lines[r].strip() or r1 == r2:
                n += 1
                a.lines[r] = change(a.lines[r], n)
        a.c = len(a.lines[a.r])
        if s:
            a.anchor = r1, 0
        self._store_fields()

    def _to_list(self, sign):
        def change(line, n):
            m = markup._ITEM.match(line)
            deep = line[:len(line) - len(line.lstrip())]
            text = line[_item_width(line):] if m else line.lstrip()
            head = sign or "%d. " % n
            if m and line.lstrip().startswith(head):
                return deep + text
            return deep + head + text
        self._each_line(change)

    def cmd_list(self):
        self._to_list("- ")

    def cmd_numbers(self):
        self._to_list("")

    def cmd_indent(self):
        self._each_line(lambda ln, n: "   " + ln)

    def cmd_outdent(self):
        self._each_line(lambda ln, n: ln[min(3, len(ln) - len(ln.lstrip(" "))):])

    # ---------------------------------------------------------------- insert
    def _add(self, d):
        super()._add(d)
        self.shown = None

    def _block(self, text):
        """Put lines of their own at the cursor of the body."""
        self.pane = BODY
        self._load()
        a = self.area
        a.anchor = None
        before = "\n".join(a.lines[:a.r] + [a.lines[a.r][:a.c]])
        if before.strip():
            a.insert("\n" * max(0, 2 - (len(before) - len(before.rstrip("\n")))))
        a.insert(text)
        rest = "\n".join([a.lines[a.r][a.c:]] + a.lines[a.r + 1:])
        if rest.strip():
            at = a.r, a.c
            a.insert("\n" * max(0, 2 - (len(rest) - len(rest.lstrip("\n")))))
            a.r, a.c = at
        self._store_fields()

    def cmd_picture(self):
        path = self.ui.file_dialog(_("Picture: PNG, JPEG, GIF"), self._folder())
        if not path:
            return
        try:
            with open(path, "rb") as f:
                data = f.read()
        except OSError as e:
            return self.message(readable(e), error=True)
        if not picture_size(data):
            return self.ui.message(_("Picture"), _("This is not a picture in PNG, JPEG or GIF."), error=True)
        d = self.doc
        base, ext = os.path.splitext(os.path.basename(path).replace("(", "").replace(")", "").replace(" ", "-"))
        name, n = base + ext, 1
        while name in d.media and d.media[name] != data:
            n += 1
            name = "%s-%d%s" % (base, n, ext)
        with d.edit():
            d.put(d.media, name, data)
            self._block("![%s](%s)" % (base, name))

    def cmd_table(self):
        r = self.ui.form(_("Table"), [
            {"name": "cols", "label": _("&Columns:"), "type": "edit", "value": "3"},
            {"name": "rows", "label": _("&Rows:"), "type": "edit", "value": "4"}])
        if not r:
            return
        try:
            c, n = int(r["cols"]), int(r["rows"])
        except ValueError:
            c = n = 0
        if not (1 <= c <= 12 and 1 <= n <= 40):
            return self.message(_("From 1 to 12 columns and from 1 to 40 rows"), error=True)
        row = "|" + "      |" * c
        self._block("\n".join([row, "|" + "------|" * c] + [row] * (n - 1)))

    def cmd_columns(self):
        if COLUMNS in self.doc.slide.body:
            return self.message(_("This slide has two columns already"))
        self._block(COLUMNS)

    def cmd_link(self):
        a = self._in_text()
        text = a.selected()
        if "\n" in text:
            text = ""
        r = self.ui.form(_("Link"), [{"name": "text", "label": _("&Text:"), "type": "edit", "value": text},
                                     {"name": "to", "label": _("&Address:"), "type": "edit", "value": "https://"}])
        if r and r["to"].strip():
            a.insert("[%s](%s)" % (r["text"] or r["to"], r["to"].strip()))
            self._store_fields()

    def cmd_code(self):
        self._block("```\n\n```")
        self.area.r -= 1
        self.area.c = 0

    # ================================================================ clipboard
    def cmd_copy(self):
        self._load()
        a = self.area
        if a and a.selection():
            self.set_clip(a.selected())
        else:
            s = self.doc.slide
            self.set_clip(to_markdown((s,)), ("slide", s, dict(self.doc.media)))
            self.message(_("The slide is copied"))

    def cmd_cut(self):
        self._load()
        a = self.area
        if a and a.selection():
            self.set_clip(a.selected())
            a.drop()
            self._store_fields()
        elif self.pane == LIST:
            self.cmd_copy()
            self.cmd_delete()

    def cmd_paste(self):
        self._load()
        text, payload = self.get_clip()
        d = self.doc
        if self.pane == LIST or payload and payload[0] == "slide":
            if payload and payload[0] == "slide":
                new, media = (payload[1],), payload[2]
            else:
                new, media = from_markdown(text) if text and text.strip() else (), {}
            if new:
                with d.edit():
                    for k, v in media.items():
                        if k not in d.media and k in new[0].body:
                            d.put(d.media, k, v)
                    d.insert(d.at + 1, *new)
        elif text:
            self.area.insert(text.replace("\n", " ") if self.pane == TITLE else text)
            self._store_fields()

    def on_calc(self, res):
        a = self._in_text()
        a.insert(res)
        self._store_fields()

    # ================================================================ search
    def cmd_find(self):
        q = self.ui.prompt(_("Find"), _("&Text:"), self.last_find, history=self.state.get_history("find"))
        if q:
            self.last_find = q
            self.state.add_history("find", q)
            self.cmd_find_next()

    def cmd_find_next(self):
        if not self.last_find:
            return self.cmd_find()
        self._load()
        d, q = self.doc, self.last_find.lower()
        n = len(d.slides)
        here = (self.pane, self.area.r, self.area.c) if self.area else (0, 0, 0)
        for i in range(n + 1):
            at = (d.at + i) % n
            s = d.slides[at]
            for pane, text in ((TITLE, s.title), (BODY, s.body), (NOTES, s.notes)):
                for r, line in enumerate(text.split("\n")):
                    c = line.lower().find(q, here[2] if i == 0 and (pane, r) == here[:2] else 0)
                    if c < 0 or i == 0 and (pane, r) < here[:2] or i == n and (pane, r) > here[:2]:
                        continue
                    d.at, self.pane = at, pane
                    self._load()
                    a = self.area
                    a.r, a.c, a.anchor = r, c + len(q), (r, c)
                    return
        self.message(_("Not found: %s") % self.last_find, error=True)

    # ================================================================ files
    def opened(self, d):
        self.pane = LIST

    def _message_lost(self):
        self.message(_("Nothing was found in the file"), error=True)

    def cmd_import(self):
        path = self.ui.file_dialog(_("Markdown, text or presentation"), self._folder())
        if not path:
            return
        other = Deck()
        try:
            other.open(path, lambda data: self._unlock(data, os.path.basename(path)))
        except (OSError, FormatError) as e:
            return self.ui.message(_("Error"), readable(e), error=True)
        d = self.doc
        new = [s for s in other.slides if s != Slide(cover=True)]
        if not new:
            return self._message_lost()
        with d.edit():
            for k, v in other.media.items():
                d.put(d.media, k, v)
            if d.is_empty():
                d.assign(d, "slides", tuple(new))
                d.at = 0
            else:
                d.insert(d.at + 1, *new)
        self.message(_("Slides added: %d") % len(new))

    def cmd_export(self):
        d = self.doc

        def make(ext):
            if ext == ".pdf":
                return self.office.to_pdf(d.dump(".pptx"), ".pptx")
            return d.dump(ext)
        try:
            self.export(_("Export"), ((".html", _("HTML: the show in a browser")), (".pdf", "PDF, LibreOffice"), (".md", "Markdown")), make)
        except (FormatError, OSError) as e:
            self.ui.message(_("Export"), readable(e), error=True)

    def cmd_to_text(self):
        self.office.new_text(self, _("The presentation as Markdown"), self.as_text())

    def as_text(self):
        return to_markdown(self.doc.slides) + "\n"

    def reloaded(self, old, new):
        new.at = min(old.at, len(new.slides) - 1)
        self.shown = None


def _item_width(line):
    """How wide the mark of a list item is: "  - " -> 4."""
    body = line.lstrip()
    head = body.split(" ")[0]
    return len(line) - len(body) + min(len(head) + 1, len(body))
