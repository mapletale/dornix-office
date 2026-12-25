"""Sheets: the spreadsheet program."""

import curses
import time

from ded.app import _split_mods
from ded.i18n import N_, _
from ded.textutil import display_width
from ded.ui import LineEdit, clip

from . import charts, formats, numfmt, sheetio
from .base import FormatError, OfficeApp, readable
from .formula import (MAX_COLS, MAX_ROWS, FormulaError, XlError, cell_name, col_name, cycle_dollars, parse_cell,
                      parse_range, quote_sheet, range_name)
from .functions import FROM_LOCAL, FUNCS, GROUPS, TO_LOCAL
from .sheet import CHART_KINDS, COLORS, PLAIN, Cell, Chart, Workbook, framed
from .widgets import CLICK, pad

GUTTER = 6


def color_names():
    return {"red": _("Red"), "green": _("Green"), "blue": _("Blue"), "yellow": _("Yellow"), "cyan": _("Cyan"),
            "magenta": _("Magenta"), "gray": _("Gray"), "white": _("White")}


def group_names():
    return {"math": _("Mathematics"), "stat": _("Statistics"), "logic": _("Logic"), "text": _("Text"),
            "date": _("Date and time"), "lookup": _("Lookup"), "money": _("Finance"), "info": _("Information")}


class Sheets(OfficeApp):
    NAME = "sheets"
    TITLE = N_("Sheets")
    DOC = Workbook
    OPEN = formats.TABLES + formats.OFFICE_TABLES + (".html", ".htm", ".xml")
    SAVE = ((".xlsx", "Excel"), (".ods", "LibreOffice, OpenOffice"), (".csv", "CSV"), (".tsv", "TSV"))
    FKEYS = [("1", N_("Help"), "help"), ("2", N_("Save"), "save"), ("3", N_("Open"), "open"),
             ("4", N_("Edit"), "edit"), ("5", N_("Date"), "insert_date"), ("6", N_("Window"), "next_doc"),
             ("7", N_("Search"), "find"), ("8", N_("DelRow"), "delete_rows"), ("9", N_("Sum"), "autosum"),
             ("10", N_("Menu"), "menu")]
    KEYS = {"F4": "edit", "F5": "insert_date", "F8": "delete_rows", "F9": "autosum", "M-=": "autosum",
            "S-F9": "chart", "S-F3": "function", "C-g": "goto", "C-b": "bold", "C-u": "underline",
            "C-d": "fill_down", "C-e": "fill_right", "C-a": "select_all", "Del": "clear", "Backspace": "clear",
            "C-PgDn": "next_sheet", "C-PgUp": "prev_sheet", "M-PgDn": "next_sheet", "M-PgUp": "prev_sheet",
            "C-Space": "select_col", "S-F2": "save_as", "C-k": "delete_rows", "M-c": "copy_table",
            "C-t": "insert_time", "F12": "note"}
    MENU_ALT = ["f", "e", "v", "i", "o", "d", "w", "h"]

    def __init__(self, office):
        super().__init__(office)
        self.edit = None            # LineEdit while a cell is being edited
        self.edit_at = None         # (sheet, row, column) of that cell
        self.quick = False          # editing began with typing: arrows finish it
        self.point = None           # [start of the reference in the text, anchor] while choosing cells with arrows
        self.tab_col = None         # Enter after several Tabs goes back to this column
        self.moving = None          # cells that were cut: (book, sheet, area, clip text)
        self.last = {"query": "", "case": False, "whole": False, "formulas": False}
        self.formulas = False
        self.grid = True
        self.dragging = False
        self._click_at = (0, None)
        self.zones = []

    # ================================================================ menus
    def all_menus(self):
        return [
            self.file_menu((_("Export to &HTML, PDF..."), "", "export")),
            (_("&Edit"), [
                (_("&Undo"), "C-z", "undo"), (_("&Redo"), "C-y", "redo"), None,
                (_("Cu&t"), "C-x", "cut"), (_("&Copy"), "C-c", "copy"), (_("&Paste"), "C-v", "paste"),
                (_("Paste &special..."), "", "paste_special"), (_("Copy as a framed ta&ble"), "M-c", "copy_table"), None,
                (_("Edit t&he cell"), "F4", "edit"), (_("C&lear"), "Del", "clear"),
                (_("Clear for&mats"), "", "clear_formats"), None,
                (_("Fill &down"), "C-d", "fill_down"), (_("Fill r&ight"), "C-e", "fill_right"),
                (_("Fill &with a series"), "", "fill_series"), None,
                (_("&Find text..."), "F7", "find"), (_("Find &next"), "S-F7", "find_next"),
                (_("R&eplace..."), "C-r", "replace"), (_("&Go to cell..."), "C-g", "goto"),
                (_("Select &all"), "C-a", "select_all"),
            ]),
            (_("&View"), [
                (_("Free&ze panes here"), "", "freeze"), (_("S&how formulas"), "", "toggle_formulas"),
                (_("&Grid lines"), "", "toggle_grid"),
                (_("F&unction names in my language"), "", "toggle_local"), None,
                (_("Column &width..."), "", "col_width"), (_("Fit width to te&xt"), "", "fit"),
                (_("Hide &rows"), "", "hide_rows"), (_("Hide &columns"), "", "hide_cols"),
                (_("&Show hidden"), "", "unhide"), None] + self.view_items()),
            (_("I&nsert"), [
                (_("&Rows above"), "", "insert_rows"), (_("&Columns to the left"), "", "insert_cols"), None,
                (_("Delete r&ows"), "F8", "delete_rows"), (_("Delete colu&mns"), "", "delete_cols"), None,
                (_("&Sum"), "F9", "autosum"), (_("&Function..."), "S-F3", "function"),
                (_("C&hart..."), "S-F9", "chart"), (_("Charts of this sh&eet..."), "", "charts"), None,
                (_("&Date"), "F5", "insert_date"), (_("&Time"), "C-t", "insert_time"),
                (_("&Note to the cell..."), "F12", "note"), None,
                (_("N&ame of a range..."), "", "name_range"), (_("&List of names..."), "", "names"),
            ]),
            (_("F&ormat"), [
                (_("&Number format..."), "", "number_format"), (_("&More decimals"), "", "more_digits"),
                (_("&Fewer decimals"), "", "less_digits"), None,
                (_("&Bold"), "C-b", "bold"), (_("&Italic"), "", "italic"), (_("&Underline"), "C-u", "underline"),
                (_("&Text color..."), "", "text_color"), (_("Fill &color..."), "", "fill_color"),
                (_("&Wrap text (in Excel)"), "", "wrap"), (_("Bo&rders (in Excel)"), "", "border"), None,
                (_("Align &left"), "", "align_left"), (_("Align c&enter"), "", "align_center"),
                (_("Align ri&ght"), "", "align_right"), None,
                (_("&Join cells"), "", "merge"), (_("&Split cells"), "", "unmerge"),
            ]),
            (_("&Data"), [
                (_("&Sort..."), "", "sort"), (_("&Filter by this column..."), "", "filter"),
                (_("Show &all rows"), "", "filter_off"), None,
                (_("&Pivot table..."), "", "pivot"), (_("&Remove duplicates"), "", "unique"),
                (_("Split text into &columns..."), "", "split_text"), None,
                (_("&Goal seek..."), "", "goal"), (_("S&tatistics of the block"), "", "stats"),
            ]),
            self.window_menu(None, (_("Ne&xt sheet"), "C-PgDn", "next_sheet"), (_("Pre&vious sheet"), "C-PgUp", "prev_sheet"),
                             (_("Lis&t of sheets..."), "", "sheet_list"), (_("&Add a sheet..."), "", "add_sheet"),
                             (_("&Copy the sheet"), "", "copy_sheet"), (_("&Rename the sheet..."), "", "rename_sheet"),
                             (_("&Move the sheet..."), "", "move_sheet"), (_("&Delete the sheet"), "", "delete_sheet")),
            self.help_menu(),
        ]

    def checked(self):
        if not self.docs:
            return {}
        s = self.sheet
        st = s.style(s.r, s.c)
        return {"toggle_formulas": self.formulas, "toggle_grid": self.grid,
                "toggle_local": self.office.opt["local_functions"], "bold": st.bold, "italic": st.italic,
                "underline": st.underline, "wrap": st.wrap, "border": st.border, "align_left": st.align == "l",
                "align_center": st.align == "c", "align_right": st.align == "r", "freeze": s.freeze != (0, 0),
                "filter": bool(s.filter and s.filter[1])}

    @property
    def sheet(self):
        return self.doc.sheet

    def as_text(self):
        s = self.sheet
        h, w = s.size()
        area = (0, 0, h - 1, w - 1)
        if s.anchor and s.selection()[:2] != s.selection()[2:]:
            area = self.doc.used(s, s.selection())
        if not s.cells:
            return ""
        return framed(self.doc.rows_text(s, area), self.doc.aligned(s, area), self.doc.has_heads(s, area))

    # ================================================================ geometry
    def _columns(self, W):
        """[(column, x, width)] on the screen."""
        s = self.sheet
        x = GUTTER
        out = []
        order = list(range(s.freeze[1]))
        c = max(s.left, s.freeze[1])
        for c0 in order:
            w = s.width(c0)
            if w and x < W * 3 // 4:
                out.append((c0, x, w))
                x += w
        while x < W and c < MAX_COLS:
            w = s.width(c)
            if w:
                out.append((c, x, w))
                x += w
            c += 1
        return out

    def _rows(self, n):
        s = self.sheet
        out = [r for r in range(s.freeze[0]) if r not in s.hidden_rows][:max(0, n - 3)]
        r = max(s.top, s.freeze[0])
        while len(out) < n and r < MAX_ROWS:
            if r not in s.hidden_rows:
                out.append(r)
            r += 1
        return out

    def _scroll(self, n, W):
        """Bring the cursor on the screen."""
        s = self.sheet
        fr, fc = s.freeze
        if s.r >= fr:
            s.top = max(s.top, fr)
            if s.r < s.top:
                s.top = s.r
            else:
                left = n - len([r for r in range(fr) if r not in s.hidden_rows][:max(0, n - 3)])
                r, k = s.r, 1
                while r > s.top and k < left:       # how far back the screen reaches from the cursor
                    r -= 1
                    k += r not in s.hidden_rows
                if r > s.top:
                    s.top = r
        if s.c >= fc:
            s.left = max(s.left, fc)
            if s.c < s.left:
                s.left = s.c
            while s.left < s.c:
                x = next((x + w for c, x, w in self._columns(W) if c == s.c), None)
                if x is not None and x <= W:
                    break
                s.left += 1

    # ================================================================ drawing
    def draw_body(self, y, h, W):
        d, s, p, ui = self.doc, self.sheet, self.pal, self.ui
        d.local_functions = self.office.opt["local_functions"]
        n = max(1, h - 3)
        self.page = n
        self._scroll(n, W)
        cols, rows = self._columns(W), self._rows(n)
        self.zones = cols, rows, y
        cursor = self._draw_bar(y, W)
        r1, c1, r2, c2 = s.selection()
        # names of columns
        ui.fill(y + 1, 0, W, p["tabs"])
        for c, x, w in cols:
            ui.put(y + 1, x, pad(col_name(c), w - 1, "c"), p["tab_active"] if c1 <= c <= c2 else p["tabs"], W - x)
            if self.grid:
                ui.put(y + 1, x + w - 1, "│", p["tabs"])
        filtered = {c for c, _t in s.filter[1]} if s.filter else ()
        for c, x, w in cols:
            if c in filtered:
                ui.put(y + 1, x + max(0, w - 2), "▼", p["tab_mod"])
        for i in range(n):
            yy = y + 2 + i
            if i >= len(rows):
                ui.fill(yy, 0, W, p["text"])
                continue
            r = rows[i]
            ui.put(yy, 0, str(r + 1).rjust(GUTTER - 1) + " ", p["linenum_cur"] if r1 <= r <= r2 else p["linenum"])
            self._draw_row(yy, r, cols, W)
            if i + 1 < len(rows) and r + 1 == s.freeze[0] or s.freeze[0] and r < s.freeze[0] <= rows[min(i + 1, len(rows) - 1)]:
                try:
                    self.scr.chgat(yy, 0, GUTTER - 1, p["status_hi"])
                except curses.error:
                    pass
        self._draw_sheet_tabs(y + h - 1, W)
        return cursor

    def _draw_bar(self, y, W):
        """The line with the name and the content of the cell."""
        d, s, p, ui = self.doc, self.sheet, self.pal, self.ui
        ui.fill(y, 0, W, p["input"])
        if self.edit:
            sheet, r, c = self.edit_at
            ui.put(y, 0, pad(" " + cell_name(r, c), 9), p["status_acc"])
            return self.edit.draw(ui, y, 10, W - 11, p["input_focus"], True)
        area = s.selection()
        name = cell_name(s.r, s.c)
        for key, target in d.names.items():
            if target.replace("$", "") == "=" + quote_sheet(s.name) + "!" + range_name(*area):
                name = d.labels[key]
        ui.put(y, 0, pad(" " + name, 9), p["status_hi"])
        text = d.source(s.r, s.c).replace("\n", "¶")
        ui.put(y, 10, clip(text, W - 11)[0], p["input"])
        return None

    def _look(self, st, color, base):
        a = self.pal.mix(color or st.color, st.fill, base)
        if st.bold:
            if not (color or st.color or st.fill):
                a = self.pal["syn_tag" + ("_cur" if base == "curline" else "")]
            if self.pal.bold or not curses.has_colors():
                a |= curses.A_BOLD
        if st.underline or st.italic:
            a |= curses.A_UNDERLINE
        return a

    def _draw_row(self, y, r, cols, W):
        """The last column of the screen that belongs to a cell is the line between it and the next one.
        A selected cell is shown exactly between two such lines."""
        d, s, p, ui = self.doc, self.sheet, self.pal, self.ui
        r1, c1, r2, c2 = s.selection()
        base = "curline" if r == s.r else "text"
        ui.fill(y, 0 + GUTTER, W - GUTTER, p[base])
        line = "│" if self.grid else " "
        gray = p.mix("gray", None, base)
        texts = []                  # drawn after the background: a long text runs over empty cells
        shown = {c: (x, w) for c, x, w in cols}
        marked = r1 <= r <= r2
        cells = []                  # (column, last column, x, width, merged, cell with the content)
        for c, x, w in cols:
            m = s.merged(r, c)
            last, home = c, (r, c)
            if m:
                if c > m[1] and c - 1 in shown:
                    continue        # covered by the cell to the left
                home = m[:2]
                inside = [i for i in range(c, m[3] + 1) if i in shown]
                last, w = inside[-1], sum(shown[i][1] for i in inside)
            cells.append((c, last, x, w, m, home))
        fills = [s.style(*cell[5]).fill for cell in cells] + [None]
        ground = {}                 # column of the screen: color of a text there if it is not the color of the text
        for i, (c, last, x, w, m, home) in enumerate(cells):
            cell = s.cells.get(home)
            st = cell.style if cell is not None else s.style(*home)
            selected = marked and c1 <= c <= c2
            at_cursor = r == s.r and (c == s.c or m and s.merged(s.r, s.c) == m)
            text, color, v = "", None, None
            edited = self.edit and (s,) + home == self.edit_at
            if home[0] == r and edited:
                text, v = self.edit.text, ""
            elif home[0] == r and cell is not None and cell.v is not None:
                if self.formulas and cell.is_formula:
                    text, v = d.source(*home), ""
                else:
                    text, color, v = d.shown(s, home[0], home[1], w - 1)
            text = text.replace("\n", " ").replace("\t", " ")
            plain = self._look(st, color, base)
            a = p["list_sel"] if at_cursor else p["sel"] if selected else plain
            ui.fill(y, x, min(w - 1, W - x), a)
            # the line: of the block when both sides are in it, of the filling when both have the same one
            if selected and last < c2:
                la, mark = p["sel"], " "
            elif st.fill and fills[i + 1] == st.fill:
                la, mark = p.mix(None, st.fill, base), " "
            else:
                la, mark = gray, line
            if at_cursor or selected or st.fill:
                ground.update(dict.fromkeys(range(x, x + w - 1), a))
            if la != gray:
                ground[x + w - 1] = la
            if home in s.notes and home[0] == r:
                ui.put(y, x + w - 1, "■", p.mix("red", None, base))
            else:
                ui.put(y, x + w - 1, mark, la)
            if not text:
                continue
            number = type(v) in (int, float)
            tw = display_width(text)
            align = st.align or ("r" if number else "c" if isinstance(v, (bool, XlError)) else "l")
            if tw > w - 1 and number:
                text = "#" * (w - 1)
            elif tw > w - 1 and align == "l" and not m:
                room, k = w, c + 1
                while tw >= room and k in shown and not s.merged(r, k):
                    other = s.cells.get((r, k))
                    if other is not None and other.v is not None or self.edit and self.edit_at == (s, r, k):
                        break
                    room += shown[k][1]
                    k += 1
                text = clip(text, room - 1)[0]
            else:
                text = pad(text, w - 1, align)
            texts.append((x, text, self._look(st._replace(fill=None), color, base) if st.fill else plain))
        for x, text, look in texts:
            run, start, attr = "", x, None
            for ch in text:         # over the neighbours with their own background
                a = ground.get(x, look)
                if a != attr and run:
                    ui.put(y, start, run, attr, W - start)
                    run, start = "", x
                run, attr = run + ch, a
                x += display_width(ch)
            ui.put(y, start, run, attr, W - start)

    def _draw_sheet_tabs(self, y, W):
        d, p, ui = self.doc, self.pal, self.ui
        ui.fill(y, 0, W, p["tabs"])
        self.sheet_x = []
        labels = [" %s%s " % (s.name, "*" if s.charts else "") for s in d.sheets]
        start = 0
        while sum(display_width(t) + 1 for t in labels[start:d.active + 1]) > W - 6 and start < d.active:
            start += 1
        x = 1
        for i in range(start, len(labels)):
            if x >= W - 4:
                break
            n = ui.put(y, x, labels[i], p["tab_active"] if i == d.active else p["tabs"], W - 4 - x)
            self.sheet_x.append((x, x + n, i))
            x += n
            ui.put(y, x, "│", p["tabs"])
            x += 1
        ui.put(y, x, " + ", p["tab_mod"])
        self.sheet_x.append((x, x + 3, None))
        if d.sheets[d.active].charts:
            note = _("* charts: %d (Insert - Charts)") % len(d.sheet.charts)
            if x + 5 + display_width(note) < W:
                ui.put(y, W - display_width(note) - 1, note, p["tabs"])

    def status_left(self):
        s = self.sheet
        if self.edit:
            return self._hint()
        note = s.notes.get((s.r, s.c))
        if note:
            return "■ " + note.replace("\n", " ")
        return super().status_left()

    def status_parts(self):
        s, d = self.sheet, self.doc
        if self.edit:
            return []
        area = s.selection()
        out = []
        if area[:2] != area[2:]:
            nums, count = [], 0
            for r, c in d.filled(s, area):
                if r in s.hidden_rows or c in s.hidden_cols:
                    continue
                if len(nums) > 200000:
                    break
                v = d.value(r, c)
                if v is not None:
                    count += 1
                    if type(v) in (int, float):
                        nums.append(v)
            if nums:
                import math
                total = math.fsum(nums)
                fmt = s.style(area[0], area[1]).fmt
                fmt = fmt if fmt and not numfmt.is_date_code(fmt) else None
                out += [(" %s %s " % (_("Sum"), numfmt.show(float("%.15g" % total), fmt)[0]), "status_hi"),
                        (" %s %s " % (_("Avg"), numfmt.show(total / len(nums), fmt)[0]), "status")]
            out.append((" %s %d " % (_("Count"), count), "status"))
            out.append((" " + range_name(*area) + " ", "status_hi"))
        elif s.filter and s.filter[1]:
            (r1, _c, r2, _c2), _t = s.filter
            out.append((_(" SHOWN: %d of %d ") % (sum(1 for r in range(r1 + 1, r2 + 1) if r not in s.hidden_rows),
                                                  r2 - r1), "status_acc"))
        return out

    # ================================================================ editing a cell
    def start_edit(self, text=None):
        """text: the key that began it; None: edit what is in the cell."""
        s = self.sheet
        m = s.merged(s.r, s.c)
        if m:
            s.r, s.c = m[:2]
        s.anchor = None
        self.edit = LineEdit(self.doc.source(s.r, s.c) if text is None else text)
        self.edit.fresh = False
        self.edit_at = s, s.r, s.c
        self.quick = text is not None
        self.point = None

    def _home(self):
        """Show the sheet with the edited cell again."""
        s, r, c = self.edit_at
        self.doc.active = self.doc.sheets.index(s)
        s.r, s.c, s.anchor = r, c, None

    def finish(self):
        """Write the edited text into the cell. False: it is not a formula that can be read."""
        text = self.edit.text
        s, r, c = self.edit_at
        try:
            cell = self.doc.typed(text, s.style(r, c), s)
        except FormulaError as e:
            self.edit.pos = min(len(text), e.pos + 1) if e.pos else len(text)
            self.message(_("The formula has a mistake here, Esc - leave it"), error=True)
            return False
        self._home()
        self.edit = None
        if text != self.doc.source(r, c):
            with self.doc.edit():
                self.doc.set(s, r, c, cell)
                self._grow_width(s, r, c)
        v = self.doc.value(r, c, s)
        if isinstance(v, XlError) and v.code == "#CIRC!":
            self.message(_("The formula depends on itself"), error=True)
        return True

    def _grow_width(self, s, r, c):
        """A number that does not fit gets a wider column, as in Excel."""
        v = self.doc.value(r, c, s)
        if type(v) in (int, float) and not s.merged(r, c):
            n = display_width(self.doc.shown(s, r, c)[0])
            cell = s.cells.get((r, c))
            if n > s.width(c) - 1 > 0 and cell is not None and cell.style.fmt:
                self.doc.set_width(s, c, min(n + 1, 40))

    def _may_point(self):
        """Is the cursor where a reference can stand?"""
        e = self.edit
        if not e.text.startswith("=") or e.pos != len(e.text):
            return False
        return self.point is not None or e.text.rstrip()[-1:] in "=(+-*/^&<>,;:\\"

    def _set_point(self):
        """Put the reference to the chosen cells into the text."""
        s, d = self.sheet, self.doc
        ref = range_name(*s.selection())
        if s is not self.edit_at[0]:
            ref = quote_sheet(s.name) + "!" + ref
        self.edit.text = self.edit.text[:self.point] + ref
        self.edit.pos = len(self.edit.text)
        del d

    def _edit_key(self, k):
        e = self.edit
        mods, base = _split_mods(k) if isinstance(k, str) else ((), "")
        if base in ("Left", "Right", "Up", "Down", "PgUp", "PgDn", "Home", "End") and self._may_point():
            if "C" in mods and base in ("PgUp", "PgDn"):
                self._next_sheet(1 if base == "PgDn" else -1)
            elif base in ("Home", "End") and self.point is None:
                e.handle(k)
                return
            else:
                if self.point is None:
                    self.point = len(e.text)
                    if self.sheet is self.edit_at[0]:
                        self.sheet.r, self.sheet.c = self.edit_at[1:]
                    self.sheet.anchor = None
                self._move(base, mods)
            if self.point is None:
                self.point = len(e.text)
            self._set_point()
            return
        self.point = None
        if k == "Esc":
            self._home()
            self.edit = None
        elif k == "Tab" and self._fit():
            self._complete()
        elif k in ("Enter", "S-Enter", "Tab", "S-Tab"):
            if self.finish():
                self._after_enter(k)
        elif k == "F4":
            e.text, e.pos = cycle_dollars(e.text, e.pos)
        elif k in ("C-Space", "M-/", "M-Right"):
            self._complete()
        elif k == "S-F3":
            self.cmd_function()
        elif k == "C-t":
            e.handle(time.strftime("%H:%M"))
        elif base in ("Up", "Down", "PgUp", "PgDn") or self.quick and base in ("Left", "Right"):
            if self.finish():
                self.sheet.anchor = None
                self._move(base, ())
        elif k in ("F2", "C-s", "F10", "F6", "M-q", "F11", "C-F6", "M-x", "C-q"):
            if self.finish():       # commands work on the finished cell
                self.handle(k)
        else:
            if isinstance(k, tuple):
                k = ("Paste", " ".join(k[1].split("\n")).rstrip())
            e.handle(k)

    def _after_enter(self, k):
        s = self.sheet
        if k == "Tab":
            if self.tab_col is None:
                self.tab_col = s.c
            self._step(0, 1)
        elif k == "S-Tab":
            self._step(0, -1)
        else:
            if self.tab_col is not None:
                s.c, self.tab_col = self.tab_col, None
            self._step(-1 if k == "S-Enter" else 1, 0)

    def _word(self):
        """(start, the name being typed before the cursor)"""
        e = self.edit
        i = e.pos
        while i > 0 and (e.text[i - 1].isalnum() or e.text[i - 1] in "._"):
            i -= 1
        return i, e.text[i:e.pos]

    def _fit(self):
        """Names of functions that begin with what is typed before the cursor in a formula."""
        e = self.edit
        word = self._word()[1].upper()
        if not e.text.startswith("=") or not word or word[0].isdigit() or parse_cell(word) or \
                e.text[e.pos:e.pos + 1] == "(" or e.text[:e.pos].count('"') % 2 or word.lower() in self.doc.names:
            return []
        return sorted(n for n in self._names() if n.startswith(word))

    def _names(self):
        """{name as it is shown: function}"""
        local = self.doc._names()
        return {local.get(n, n): f for n, f in FUNCS.items() if f.group}

    def _hint(self):
        """Help while a formula is typed: names that fit or arguments of the function."""
        e = self.edit
        if not e.text.startswith("="):
            return _("Enter - ready   Esc - leave it")
        fit = self._fit()
        if fit:
            return _("Tab: ") + "  ".join(fit[:12])
        # the function whose bracket is open at the cursor
        depth, i, commas = 0, e.pos - 1, 0
        quoted = e.text[:e.pos].count('"') % 2
        while i > 0 and not quoted:
            ch = e.text[i]
            if ch == ")":
                depth += 1
            elif ch == "(":
                if depth == 0:
                    j = i
                    while j > 0 and (e.text[j - 1].isalnum() or e.text[j - 1] in "._"):
                        j -= 1
                    name = e.text[j:i].upper()
                    f = FUNCS.get(FROM_LOCAL.get(name, name))
                    if f:
                        return self.signature(name, f, commas)
                    break
                depth -= 1
            elif ch in ",;" and depth == 0:
                commas += 1
            i -= 1
        return _("Arrows - choose a cell   F4 - $   Shift+F3 - functions")

    def signature(self, name, f, at=None):
        """SUM(number; ...), the current argument in brackets."""
        parts = [p.strip() for p in f.args.split(",")] if f.args else []
        out = []
        for i, p in enumerate(parts):
            core = p.strip("[]")
            word = core if core == "..." else _(core.replace("_", " "))
            word = "[%s]" % word if p.startswith("[") else word
            out.append("►" + word if i == at else word)
        return "%s(%s)" % (name, ("; " if self.doc._comma() else ", ").join(out))

    def _complete(self):
        i, word = self._word()
        fit = sorted(n for n in self._names() if n.startswith(word.upper()))
        if not fit:
            return
        k = 0 if len(fit) == 1 else self.ui.choose(
            _("Functions"), [self.signature(n, self._names()[n]) for n in fit], filterable=True)
        if k is not None:
            self._insert_function(i, fit[k])

    def _insert_function(self, start, name):
        e = self.edit
        tail = e.text[e.pos:]
        e.text = e.text[:start] + name + ("" if tail.startswith("(") else "(") + tail
        e.pos = start + len(name) + 1

    def cmd_function(self):
        names = group_names()
        g = self.ui.choose(_("Functions"), [names[k] for k in GROUPS] + [_("All")], len(GROUPS))
        if g is None:
            return
        funcs = self._names()
        some = sorted(n for n, f in funcs.items() if g == len(GROUPS) or f.group == GROUPS[g])
        rows = []
        for n in some:
            en = funcs[n].name
            rows.append(self.signature(n, funcs[n]) + ("" if en == n else "   " + en))
        i = self.ui.choose(_("Functions"), rows, filterable=True)
        if i is None:
            return
        if not self.edit:
            self.start_edit("=")
        self._insert_function(self.edit.pos, some[i])

    # ================================================================ keys
    def on_key(self, k):
        if self.edit:
            self._edit_key(k)
            return True
        s = self.sheet
        if isinstance(k, tuple):
            self._paste_text(k[1])
            return True
        mods, base = _split_mods(k)
        if base in ("Left", "Right", "Up", "Down", "Home", "End", "PgUp", "PgDn") and k not in self.bind and "M" not in mods:
            self.tab_col = None
            self._move(base, mods)
            return True
        if k in ("Enter", "Tab", "S-Tab"):
            area = s.selection()
            if s.anchor and area[:2] != area[2:]:
                self._walk(k)
            else:
                self._after_enter(k)
            return True
        if k == "Esc":
            s.anchor = None
            self.moving = None
            return True
        if len(k) == 1 and (k >= " "):
            self.start_edit(k)
            return True
        return False

    def _walk(self, k):
        """Enter and Tab inside of a selection visit its cells."""
        s = self.sheet
        r1, c1, r2, c2 = s.selection()
        # the cursor is a corner of the selection, so the selection turns into a single cell
        s.anchor = None
        s.r, s.c = (min(r1 + 1, r2), c1) if k == "Enter" else (r1, min(c1 + 1, c2))

    def _visible(self, r, c, dr, dc):
        s = self.sheet
        while 0 <= r < MAX_ROWS and r in s.hidden_rows and dr:
            r += dr
        while 0 <= c < MAX_COLS and s.width(c) == 0 and dc:
            c += dc
        if not (0 <= r < MAX_ROWS and 0 <= c < MAX_COLS):
            return None
        return r, c

    def _step(self, dr, dc):
        s = self.sheet
        m = s.merged(s.r, s.c)
        r, c = s.r, s.c
        if m and s.anchor is None:
            r = m[2] if dr > 0 else m[0] if dr < 0 else r
            c = m[3] if dc > 0 else m[1] if dc < 0 else c
        new = self._visible(r + dr, c + dc, dr, dc)
        if new:
            s.r, s.c = new
            m = s.merged(*new)
            if m and s.anchor is None:
                s.r, s.c = (m[0] if dr else s.r), (m[1] if dc else s.c)

    def _move(self, base, mods):
        s = self.sheet
        if "S" in mods:
            if s.anchor is None:
                s.anchor = s.r, s.c
        else:
            s.anchor = None
        ctrl = "C" in mods
        h, w = s.size()
        if base in ("Left", "Right", "Up", "Down"):
            d = {"Left": (0, -1), "Right": (0, 1), "Up": (-1, 0), "Down": (1, 0)}[base]
            if ctrl:
                s.r, s.c = self._edge(*d)
            else:
                self._step(*d)
        elif base == "Home":
            if ctrl:
                s.r, s.c = s.freeze
            else:
                s.c = 0
        elif base == "End":
            if ctrl:
                s.r, s.c = max(h - 1, 0), max(w - 1, 0)
            else:
                s.c = max((c for r, c in s.cells if r == s.r and s.cells[r, c].v is not None), default=0)
        else:
            step = max(1, self.page - s.freeze[0] - 1) * (1 if base == "PgDn" else -1)
            r = max(0, min(s.r + step, MAX_ROWS - 1))
            s.top = max(s.freeze[0], s.top + step)
            new = self._visible(r, s.c, 1, 0)
            s.r = new[0] if new else r

    def _edge(self, dr, dc):
        """Ctrl+arrow: to the end of the filled block or to the next one."""
        s = self.sheet
        h, w = s.size()

        def full(r, c):
            cell = s.cells.get((r, c))
            return cell is not None and cell.v is not None
        r, c = s.r, s.c
        inside = full(r, c) and full(r + dr, c + dc)
        while True:
            nr, nc = r + dr, c + dc
            if not (0 <= nr < MAX_ROWS and 0 <= nc < MAX_COLS):
                return r, c
            if inside and not full(nr, nc):
                return r, c
            r, c = nr, nc
            if not inside and full(r, c):
                return r, c
            if dr > 0 and r >= h:
                return MAX_ROWS - 1, c
            if dc > 0 and c >= w:
                return r, MAX_COLS - 1

    # ---------------------------------------------------------------- mouse
    def _cell_at(self, y, x):
        cols, rows, y0 = self.zones
        i = y - y0 - 2
        r = rows[i] if 0 <= i < len(rows) else None
        c = next((c for c, cx, w in cols if cx <= x < cx + w), None)
        return r, c

    def on_wheel(self, step, y, x):
        s = self.sheet
        for _i in range(3):
            self.doc.sheet.top = max(s.freeze[0], s.top + step)
        # the cursor goes along, otherwise the screen would jump back
        s.r = max(0 if s.top <= s.freeze[0] else s.top, min(s.r, s.top + self.page - s.freeze[0] - 1))
        s.anchor = None

    def on_click(self, y, x, bs):
        s = self.sheet
        y0 = self.zones[2]
        if bs & CLICK:
            if y == self.y0 + self.h0 - 1:
                for a, b, i in self.sheet_x:
                    if a <= x < b:
                        if self.edit and not self._may_point() and not self.finish():
                            return
                        return self.cmd_add_sheet() if i is None else setattr(self.doc, "active", i)
                return
            if y == y0 and x > 9 and not self.edit:
                return self.start_edit()
            r, c = self._cell_at(y, x)
            if self.edit:
                if r is not None and c is not None and self._may_point():
                    if self.point is None:
                        self.point = len(self.edit.text)
                    s.r, s.c, s.anchor = r, c, None
                    self.dragging = True
                    return self._set_point()
                if not self.finish():
                    return
                s = self.sheet
            if y == y0 + 1:
                if x < GUTTER:
                    return self.cmd_select_all()
                if c is not None:
                    s.anchor, s.r, s.c = (0, c), MAX_ROWS - 1, c
                    s.r, s.anchor = 0, (MAX_ROWS - 1, c)
                return
            if r is None:
                return
            if x < GUTTER:
                s.r, s.c, s.anchor = r, 0, (r, MAX_COLS - 1)
                return
            if c is None:
                return
            now = time.monotonic()
            if self._click_at[1] == (r, c) and now - self._click_at[0] < 0.4 or bs & curses.BUTTON1_DOUBLE_CLICKED:
                s.r, s.c = r, c
                self._click_at = 0, None
                return self.start_edit()
            self._click_at = now, (r, c)
            if bs & curses.BUTTON_SHIFT:
                s.anchor = s.anchor or (s.r, s.c)
                s.r, s.c = r, c
            else:
                s.r, s.c, s.anchor = r, c, None
            self.dragging = True
            self.tab_col = None
        elif bs & curses.REPORT_MOUSE_POSITION and self.dragging:
            r, c = self._cell_at(y, x)
            if r is not None and c is not None and (r, c) != (s.r, s.c):
                s.anchor = s.anchor or (s.r, s.c)
                s.r, s.c = r, c
                if self.edit and self.point is not None:
                    self._set_point()
        elif bs & curses.BUTTON1_RELEASED:
            self.dragging = False

    # ================================================================ commands: edit
    def cmd_edit(self):
        self.start_edit()

    def cmd_clear(self):
        s = self.sheet
        with self.doc.edit():
            self.doc.clear_range(s, s.selection())

    def cmd_clear_formats(self):
        s = self.sheet
        with self.doc.edit():
            self.doc.clear_range(s, s.selection(), values=False, styles=True)

    def cmd_select_all(self):
        s = self.sheet
        h, w = s.size()
        s.r, s.c, s.anchor = 0, 0, (max(h - 1, 0), max(w - 1, 0))

    def cmd_select_col(self):
        s = self.sheet
        s.anchor, s.r = (MAX_ROWS - 1, s.c), 0

    def cmd_copy(self, quiet=False):
        s = self.sheet
        block = self.doc.copy_block(s, s.selection())
        text = "\n".join("\t".join(row) for row in self.doc.rows_text(s, block["area"]))
        self.set_clip(text, block)
        self.moving = None
        if not quiet:
            self.message(_("Copied: %s") % range_name(*s.selection()))
        return text

    def cmd_cut(self):
        s = self.sheet
        text = self.cmd_copy(quiet=True)
        self.moving = self.doc, s, s.selection(), text
        self.message(_("Now go to the new place and press Ctrl+V"))

    def cmd_paste(self):
        text, block = self.get_clip()
        s, d = self.sheet, self.doc
        if self.moving and self.moving[0] is d and self.moving[3] == text and self.moving[1] in d.sheets:
            _d, src, area, _t = self.moving
            self.moving = None
            r1, c1 = s.selection()[:2]
            with d.edit():
                area = d.move(src, area, s, r1, c1)
            self._select(area)
            return
        if isinstance(block, dict) and block.get("kind") == "cells":
            return self._paste("all")
        if not text:
            self.message(_("Clipboard is empty"))
            return
        self._paste_text(text)

    def _paste(self, what):
        block = self.get_clip()[1]
        s, d = self.sheet, self.doc
        area = s.selection()
        with d.edit():
            done = d.paste_block(s, area[0], area[1], block, area, what)
        self._select(done)

    def _select(self, area):
        s = self.sheet
        s.r, s.c = area[:2]
        s.anchor = tuple(area[2:]) if area[:2] != area[2:] else None

    def _paste_text(self, text):
        s, d = self.sheet, self.doc
        r, c = s.selection()[:2]
        with d.edit():
            area = d.paste_text(s, r, c, text)
        self._select(area)

    def cmd_paste_special(self):
        text, block = self.get_clip()
        if not (isinstance(block, dict) and block.get("kind") == "cells"):
            return self.cmd_paste()
        kinds = [("values", _("Values without formulas")), ("styles", _("Only the look")),
                 ("turn", _("Rows become columns"))]
        i = self.ui.choose(_("Paste"), [n for _k, n in kinds])
        if i is not None:
            self._paste(kinds[i][0])

    def cmd_copy_table(self):
        s, d = self.sheet, self.doc
        area = d.table_at(s)
        self.set_clip(framed(d.rows_text(s, area), d.aligned(s, area), d.has_heads(s, area)) + "\n")
        self.message(_("The table with frames is copied, paste it into a text"))

    def on_calc(self, res):
        with self.doc.edit():
            self.doc.type_in(self.sheet, self.sheet.r, self.sheet.c, res)

    def _fill(self, down, copy):
        s = self.sheet
        area = s.selection()
        k = 0 if down else 1
        if area[k] == area[k + 2]:          # nothing below is selected: take the cell above
            if area[k] == 0:
                return
            area = (area[0] - 1,) + area[1:] if down else (area[0], area[1] - 1) + area[2:]
        area = self.doc.used(s, area) if area[2] == MAX_ROWS - 1 or area[3] == MAX_COLS - 1 else area
        with self.doc.edit():
            self.doc.fill(s, area, down, copy)

    def cmd_fill_down(self):
        self._fill(True, True)

    def cmd_fill_right(self):
        self._fill(False, True)

    def cmd_fill_series(self):
        s = self.sheet
        r1, c1, r2, c2 = s.selection()
        if (r1, c1) == (r2, c2):
            self.message(_("Select the first cells and the empty ones after them"), error=True)
            return
        down = any(s.cells.get((r1, c)) is not None for c in range(c1, c2 + 1)) and r2 > r1 and (
            c1 == c2 or any((r1, c) in s.cells for c in range(c1 + 1, c2 + 1)) or r2 - r1 > c2 - c1)
        self._fill(down, False)

    # ---------------------------------------------------------------- find
    def _find_form(self, title, replace):
        f = [{"type": "edit", "name": "query", "label": _("Find:"), "value": self.last["query"],
              "history": self.state.get_history("find")}]
        if replace:
            f.append({"type": "edit", "name": "to", "label": _("Replace with:"), "value": self.last.get("to", ""),
                      "history": self.state.get_history("replace")})
        f += [{"type": "check", "name": "case", "label": _("&Match case"), "value": self.last["case"]},
              {"type": "check", "name": "whole", "label": _("&Whole cell"), "value": self.last["whole"]}]
        if not replace:
            f.append({"type": "check", "name": "formulas", "label": _("Look in &formulas"),
                      "value": self.last["formulas"]})
        r = self.ui.form(title, f)
        if not r or not r["query"]:
            return None
        self.last.update(r)
        private = any(d.lock is not None for d in self.docs)
        self.state.add_history("find", r["query"], private)
        if replace and r["to"]:
            self.state.add_history("replace", r["to"], private)
        return r

    def _test(self):
        q, case, whole = self.last["query"], self.last["case"], self.last["whole"]
        q = q if case else q.lower()

        def test(text):
            text = text if case else text.lower()
            return text == q if whole else q in text
        return test

    def cmd_find(self):
        if self._find_form(_("Find"), False):
            self.cmd_find_next()

    def cmd_find_next(self):
        if not self.last["query"]:
            return self.cmd_find()
        d, test = self.doc, self._test()
        n = len(d.sheets)
        start = self.sheet.r, self.sheet.c
        for i in range(n + 1):
            s = d.sheets[(d.active + i) % n]
            for key in sorted(s.cells):
                if i == 0 and key <= start or i == n and key > start:
                    continue
                if test(d.source(key[0], key[1], s) if self.last["formulas"] else d.shown(s, *key)[0]):
                    d.active = (d.active + i) % n
                    s.r, s.c, s.anchor = key[0], key[1], None
                    return
        self.message(_("Not found: %s") % self.last["query"], error=True)

    def cmd_replace(self):
        import re
        if not self._find_form(_("Replace"), True):
            return
        d, s, test = self.doc, self.sheet, self._test()
        area = s.selection()
        inside = area[:2] != area[2:]
        rx = re.compile(re.escape(self.last["query"]), 0 if self.last["case"] else re.I)
        n = 0
        with d.edit():
            for key in (d.filled(s, area) if inside else sorted(s.cells)):
                text = d.source(key[0], key[1], s)
                if text and test(text):
                    try:
                        d.type_in(s, key[0], key[1], rx.sub(lambda _m: self.last["to"], text))
                        n += 1
                    except FormulaError:
                        pass
        self.message(_("Cells changed: %d") % n if n else _("Not found: %s") % self.last["query"], error=not n)

    def cmd_goto(self):
        d = self.doc
        text = self.ui.prompt(_("Go to"), _("Cell, range or name (B12, Sheet2!A1, total):"), "", width=56)
        if not text:
            return
        self._goto(text.strip().lstrip("="))
        del d

    def _goto(self, text):
        d = self.doc
        target = d.names.get(text.lower(), "=" + text)[1:]
        sheet, _x, ref = target.rpartition("!")
        area = parse_range(ref)
        s = d.find(sheet.strip("'").replace("''", "'")) if sheet else self.sheet
        if area is None or s is None:
            self.message(_("There is no such place: %s") % text, error=True)
            return
        d.active = d.sheets.index(s)
        self._select(area)

    # ================================================================ view
    def cmd_freeze(self):
        s = self.sheet
        value = (0, 0) if s.freeze != (0, 0) else (s.r, s.c)
        if value == (0, 0) and s.freeze == (0, 0):
            self.message(_("Go to the first cell that should move, then freeze"), error=True)
            return
        with self.doc.edit():
            self.doc.assign(s, "freeze", value)
        self.message(_("Rows above and columns to the left stay in place") if value != (0, 0) else _("Not frozen any more"))

    def cmd_toggle_formulas(self):
        self.formulas = not self.formulas

    def cmd_toggle_grid(self):
        self.grid = not self.grid

    def cmd_toggle_local(self):
        self.office.set_option("local_functions", not self.office.opt["local_functions"])

    def cmd_col_width(self):
        s = self.sheet
        _r1, c1, _r2, c2 = s.selection()
        n = self._ask_int(_("Column width"), _("Width in characters:"), s.width(s.c) or 10, 1, 200)
        if n:
            with self.doc.edit():
                for c in range(c1, min(c2, c1 + 500) + 1):
                    self.doc.set_width(s, c, n)

    def cmd_fit(self):
        s = self.sheet
        _r1, c1, _r2, c2 = s.selection()
        with self.doc.edit():
            for c in range(c1, max(c1, min(c2, s.size()[1])) + 1):
                self.doc.fit_width(s, c)

    def _hide(self, attr, lines):
        with self.doc.edit():
            self.doc.assign(self.sheet, attr, getattr(self.sheet, attr) | frozenset(lines))
        self.sheet.anchor = None
        self._step(*((1, 0) if attr == "hidden_rows" else (0, 1)))

    def cmd_hide_rows(self):
        r1, _c1, r2, _c2 = self.sheet.selection()
        if r2 - r1 < MAX_ROWS - 1:
            self._hide("hidden_rows", range(r1, r2 + 1))

    def cmd_hide_cols(self):
        _r1, c1, _r2, c2 = self.sheet.selection()
        if c2 - c1 < MAX_COLS - 1:
            self._hide("hidden_cols", range(c1, c2 + 1))

    def cmd_unhide(self):
        s = self.sheet
        with self.doc.edit():
            self.doc.assign(s, "hidden_rows", frozenset())
            self.doc.assign(s, "hidden_cols", frozenset())
            if s.filter:
                self.doc.assign(s, "filter", (s.filter[0], ()))

    # ================================================================ insert
    def _lines(self, rows, sign):
        s = self.sheet
        r1, c1, r2, c2 = s.selection()
        at, n = (r1, r2 - r1 + 1) if rows else (c1, c2 - c1 + 1)
        if n >= (MAX_ROWS if rows else MAX_COLS):
            self.message(_("Select some rows or columns, not all"), error=True)
            return
        with self.doc.edit():
            self.doc.insert(s, rows, at, sign * n)
        if sign < 0:
            s.r, s.c, s.anchor = r1 if rows else s.r, s.c if rows else c1, None
            self.message((_("Rows deleted: %d") if rows else _("Columns deleted: %d")) % n)

    def cmd_insert_rows(self):
        self._lines(True, 1)

    def cmd_insert_cols(self):
        self._lines(False, 1)

    def cmd_delete_rows(self):
        self._lines(True, -1)

    def cmd_delete_cols(self):
        self._lines(False, -1)

    def cmd_autosum(self):
        s, d = self.sheet, self.doc
        area = s.selection()

        def number(r, c):
            return type(d.value(r, c)) in (int, float)
        if area[:2] != area[2:]:                # sums under the selected columns
            r1, c1, r2, c2 = d.used(s, area)
            with d.edit():
                if r1 == r2:
                    d.type_in(s, r1, c2 + 1, "=SUM(%s)" % range_name(r1, c1, r2, c2))
                    at = r1, c2 + 1
                else:
                    empty = all(d.value(r2, c) is None for c in range(c1, c2 + 1))
                    end = r2 if empty else r2 + 1
                    for c in range(c1, c2 + 1):
                        if any(number(r, c) for r in range(r1, end)):
                            d.type_in(s, end, c, "=SUM(%s)" % range_name(r1, c, end - 1, c))
                    at = end, c1
            s.r, s.c, s.anchor = at[0], at[1], None
            return
        r, c = s.r, s.c
        a = r
        while a > 0 and number(a - 1, c):
            a -= 1
        ref = range_name(a, c, r - 1, c) if a < r else None
        if ref is None:
            b = c
            while b > 0 and number(r, b - 1):
                b -= 1
            ref = range_name(r, b, r, c - 1) if b < c else ""
        name = d._names().get("SUM", "SUM")
        self.start_edit("=%s(%s)" % (name, ref))
        if not ref:
            self.edit.pos -= 1
            self.edit.text = self.edit.text[:-1]

    def cmd_insert_date(self):
        s = self.sheet
        from .sheet import today_serial
        style = s.style(s.r, s.c)
        with self.doc.edit():
            if not numfmt.is_date_code(style.fmt):
                from .dates import date_code
                style = style._replace(fmt=date_code())
            self.doc.set(s, s.r, s.c, Cell(today_serial(), style))
            self._grow_width(s, s.r, s.c)

    def cmd_insert_time(self):
        with self.doc.edit():
            self.doc.type_in(self.sheet, self.sheet.r, self.sheet.c, time.strftime("%H:%M"))

    def cmd_note(self):
        s, d = self.sheet, self.doc
        key = s.r, s.c
        r = self.ui.form(_("Note to %s") % cell_name(*key), [
            {"type": "text", "name": "t", "label": _("Text:"), "value": s.notes.get(key, ""), "rows": 6}])
        if r is None:
            return
        from .history import GONE
        with d.edit():
            d.put(s.notes, key, r["t"].strip() or GONE)

    def cmd_name_range(self):
        s, d = self.sheet, self.doc
        area = s.selection()
        q = quote_sheet(s.name)
        target = "=" + q + "!" + ":".join("$%s$%d" % (col_name(c), r + 1) for r, c in (
            (area[:2],) if area[:2] == area[2:] else (area[:2], area[2:])))
        text = target
        while True:
            name = self.ui.prompt(_("Name of a range"), _("Name:"), "", text=text)
            if not name:
                return
            wrong = d.bad_label(name.strip())
            if not wrong:
                break
            text = wrong
        with d.edit():
            d.set_name(name.strip(), target)
        self.message(_("Now %s can be used in formulas") % name.strip())

    def cmd_names(self):
        d = self.doc
        while True:
            keys = sorted(d.names)
            if not keys:
                self.message(_("There are no names yet"))
                return
            i = self.ui.choose(_("Names"), ["%-20s %s" % (d.labels[k], d.names[k]) for k in keys],
                               hint=_("Enter - go there   Del - delete"), delete=True)
            if i is None:
                return
            if isinstance(i, tuple):
                with d.edit():
                    d.set_name(keys[i[1]], None)
                continue
            return self._goto(keys[i])

    # ================================================================ charts
    def cmd_chart(self):
        s, d = self.sheet, self.doc
        area = d.table_at(s)
        chart = d.make_chart(s, area, "column")
        if not any(v is not None for _n, vals in d.chart_data(s, chart)[1] for v in vals):
            self.message(_("Put the cursor into a table with numbers first"), error=True)
            return
        r = self._chart_form(Chart("column", "", ()), len(chart.series) > 1)
        if r is None:
            return
        made = d.make_chart(s, area, r["kind"], r["title"], by_rows=None if not r["turn"] else not self._by_rows(area))
        with d.edit():
            d.assign(s, "charts", s.charts + (made,))
        self.show_chart(len(s.charts) - 1)

    def _by_rows(self, area):
        r1, c1, r2, c2 = area
        return c2 - c1 > r2 - r1

    def _chart_form(self, ch, turn=False):
        names = charts.kind_names()
        fields = [{"type": "choice", "name": "kind", "label": _("Kind:"), "value": ch.kind,
                   "items": [(k, names[k]) for k in CHART_KINDS]},
                  {"type": "edit", "name": "title", "label": _("Title:"), "value": ch.title}]
        if turn:
            fields.append({"type": "check", "name": "turn", "label": _("&Swap rows and columns"), "value": False})
        r = self.ui.form(_("Chart"), fields, width=56)
        if r is not None:
            r.setdefault("turn", False)
        return r

    def cmd_charts(self):
        s = self.sheet
        if not s.charts:
            self.message(_("There are no charts on this sheet, Shift+F9 makes one"))
            return
        if len(s.charts) == 1:
            return self.show_chart(0)
        names = charts.kind_names()
        i = self.ui.choose(_("Charts"), ["%d. %s  %s" % (k + 1, names.get(c.kind, c.kind), c.title or
                                                         ", ".join(n for n, _v in self.doc.chart_data(s, c)[1])[:40])
                                         for k, c in enumerate(s.charts)])
        if i is not None:
            self.show_chart(i)

    def show_chart(self, i):
        """The chart on the whole screen."""
        s, d, ui, p = self.sheet, self.doc, self.ui, self.pal
        while s.charts:
            i %= len(s.charts)
            ch = s.charts[i]
            H, W = self.scr.getmaxyx()
            ui.fill(0, 0, W, p["menu"])
            ui.put(0, 1, "%s - %s %d/%d" % (d.name, _("Chart"), i + 1, len(s.charts)), p["menu"], W - 2)
            for y in range(1, H - 1):
                ui.fill(y, 0, W, p["text"])
            cv = charts.draw(ch.kind, ch.title, *d.chart_data(s, ch), w=max(20, W - 4), h=max(5, H - 4))
            for y, line in enumerate(cv.segments()):
                x = 2
                for text, slot in line:
                    a = p["text"] if slot is None else p.mix("gray") if slot < 0 else p.mix(charts.SLOTS[slot])
                    ui.put(y + 2, x, text, a)
                    x += display_width(text)
            ui.fill(H - 1, 0, W, p["status"])
            ui.put(H - 1, 1, _("Esc - back   Enter - kind and title   PgDn - next   Ctrl+C - copy as text   Del - delete"),
                   p["status"], W - 2)
            ui.refresh()
            k = ui.read_key()
            if k in ("Esc", "F10", "q"):
                break
            if k in ("PgDn", "Right", " "):
                i += 1
            elif k in ("PgUp", "Left"):
                i -= 1
            elif k in ("C-c", "C-Ins"):
                self.set_clip(cv.text() + "\n")
                self.message(_("The chart is copied as text"))
                break
            elif k == "Del":
                if ui.confirm(_("Chart"), _("Delete this chart?"), default=1, cancel=False):
                    with d.edit():
                        d.assign(s, "charts", s.charts[:i] + s.charts[i + 1:])
            elif k in ("Enter", "F4"):
                r = self._chart_form(ch)
                if r:
                    with d.edit():
                        d.assign(s, "charts", s.charts[:i] + (ch._replace(kind=r["kind"], title=r["title"]),) +
                                 s.charts[i + 1:])
        self.scr.clear()

    # ================================================================ format
    def _style(self, **changes):
        s = self.sheet
        with self.doc.edit():
            self.doc.restyle(s, s.selection(), **changes)

    def cmd_number_format(self):
        items = numfmt.presets()
        s = self.sheet
        v = self.doc.value(s.r, s.c)
        v = v if type(v) in (int, float) else 1234.5
        cur = s.style(s.r, s.c).fmt
        codes = [c for c, _n in items]
        rows = [pad(n, 30) + numfmt.show(v, c)[0] for c, n in items] + [_("Own format...")]
        i = self.ui.choose(_("Number format"), rows, codes.index(cur) if cur in codes else 0)
        if i is None:
            return
        if i == len(items):
            code = self.ui.prompt(_("Number format"), _("As in Excel, for example 0.00 or dd.mm.yy:"), cur or "")
            if not code:
                return
        else:
            code = codes[i]
        self._style(fmt=code)
        with self.doc.edit():
            for r, c in self.doc.filled(s, s.selection())[:500]:
                self._grow_width(s, r, c)

    def _digits(self, step):
        import re
        s, d = self.sheet, self.doc
        with d.edit():
            for r, c in d.filled(s, s.selection()):
                cell = s.cells[r, c]
                code = cell.style.fmt
                if numfmt.is_date_code(code) or type(d.value(r, c)) not in (int, float):
                    continue
                if not code or code == "General":
                    shown = numfmt.general(d.value(r, c))
                    m = re.search(r"[.,](\d+)$", shown)
                    code = "0" + ("." + "0" * len(m.group(1)) if m else "")

                def change(m):
                    n = max(0, min(len(m.group(2) or "") - 1 + step if m.group(2) else step, 15))
                    return m.group(1) + ("." + "0" * n if n > 0 else "")
                code = re.sub(r"([0#])(\.[0#]+)?(?![0#,.])", change, code)
                d.set(s, r, c, cell._replace(style=cell.style._replace(fmt=code)))

    def cmd_more_digits(self):
        self._digits(1)

    def cmd_less_digits(self):
        self._digits(-1)

    def _toggle(self, name):
        s = self.sheet
        r1, c1 = s.selection()[:2]
        self._style(**{name: not getattr(s.style(r1, c1), name)})

    def cmd_bold(self):
        self._toggle("bold")

    def cmd_italic(self):
        self._toggle("italic")

    def cmd_underline(self):
        self._toggle("underline")

    def cmd_wrap(self):
        self._toggle("wrap")

    def cmd_border(self):
        self._toggle("border")

    def _color(self, title, name):
        names = color_names()
        s = self.sheet
        cur = getattr(s.style(s.r, s.c), name)
        i = self.ui.choose(title, [_("No color")] + [names[c] for c in COLORS],
                           COLORS.index(cur) + 1 if cur in COLORS else 0)
        if i is not None:
            self._style(**{name: COLORS[i - 1] if i else None})

    def cmd_text_color(self):
        self._color(_("Text color"), "color")

    def cmd_fill_color(self):
        self._color(_("Fill color"), "fill")

    def _align(self, how):
        s = self.sheet
        r1, c1 = s.selection()[:2]
        self._style(align=None if s.style(r1, c1).align == how else how)

    def cmd_align_left(self):
        self._align("l")

    def cmd_align_center(self):
        self._align("c")

    def cmd_align_right(self):
        self._align("r")

    def cmd_merge(self):
        s, d = self.sheet, self.doc
        area = s.selection()
        if area[:2] == area[2:] or area[2] - area[0] > 10000:
            self.message(_("Select several cells first"), error=True)
            return
        rest = [k for k in d.filled(s, area) if k != area[:2] and s.cells[k].v is not None]
        if rest and not self.ui.confirm(_("Join cells"), _("Only the first cell keeps its content. Continue?"),
                                        default=1, cancel=False):
            return
        r1, c1, r2, c2 = area
        with d.edit():
            for k in rest:
                d.set(s, k[0], k[1], s.cells[k]._replace(v=None, text=False))
            keep = tuple(m for m in s.merges if m[2] < r1 or m[0] > r2 or m[3] < c1 or m[1] > c2)
            d.assign(s, "merges", keep + (area,))
        s.r, s.c, s.anchor = r1, c1, None

    def cmd_unmerge(self):
        s, d = self.sheet, self.doc
        r1, c1, r2, c2 = s.selection()
        with d.edit():
            d.assign(s, "merges", tuple(m for m in s.merges if m[2] < r1 or m[0] > r2 or m[3] < c1 or m[1] > c2))

    # ================================================================ data
    def _heads(self, area, heads):
        """Names of the columns of a table."""
        r1, c1, _r2, c2 = area
        out = []
        for c in range(c1, c2 + 1):
            t = self.doc.shown(self.sheet, r1, c)[0].strip() if heads else ""
            out.append((c, t or _("Column %s") % col_name(c)))
        return out

    def _table(self):
        """(area, has heads) around the cursor, or None."""
        s, d = self.sheet, self.doc
        area = d.table_at(s)
        if area[2] == area[0]:
            self.message(_("Put the cursor into a table first"), error=True)
            return None
        return area, d.has_heads(s, area)

    def cmd_sort(self):
        t = self._table()
        if t is None:
            return
        area, heads = t
        s, d = self.sheet, self.doc
        if any(m[2] >= area[0] and m[0] <= area[2] and m[3] >= area[1] and m[1] <= area[3] for m in s.merges):
            self.message(_("There are joined cells here, split them first"), error=True)
            return
        cols = self._heads(area, heads)
        first = s.c if area[1] <= s.c <= area[3] else area[1]
        fields = [{"type": "label", "label": _("Table %s") % range_name(*area)},
                  {"type": "choice", "name": "c0", "label": _("Sort by:"), "value": first, "items": cols},
                  {"type": "check", "name": "d0", "label": _("&Descending"), "value": False}]
        for i in (1, 2):
            fields += [{"type": "choice", "name": "c%d" % i, "label": _("Then by:"), "value": None,
                        "items": [(None, _("(nothing)"))] + cols},
                       {"type": "check", "name": "d%d" % i, "label": _("&Descending"), "value": False}]
        fields.append({"type": "check", "name": "heads", "label": _("The first row is &names"), "value": heads})
        r = self.ui.form(_("Sort"), fields, width=56, focus=1)
        if r is None:
            return
        keys = [(r["c%d" % i], r["d%d" % i]) for i in range(3) if r["c%d" % i] is not None]
        with d.edit():
            d.sort(s, area, keys, r["heads"])
            if s.filter and s.filter[1]:
                d.set_filter(s, s.filter)
        self.message(_("Sorted: %d rows") % (area[2] - area[0] + (0 if r["heads"] else 1)))

    def cmd_filter(self):
        s, d = self.sheet, self.doc
        if s.filter and s.filter[0][1] <= s.c <= s.filter[0][3]:
            area, conds = s.filter
            area = area[:2] + (max(area[2], d.region(s, area[0], area[1])[2]), area[3])
        else:
            t = self._table()
            if t is None:
                return
            area, conds = t[0], ()
        c = min(max(s.c, area[1]), area[3])
        counts = {}
        for r in range(area[0] + 1, area[2] + 1):
            text = d.shown(s, r, c)[0]
            counts[text] = counts.get(text, 0) + 1
        vals = sorted(counts, key=lambda t: (t == "", numfmt.parse_number(t) is None, numfmt.parse_number(t) or 0, t.lower()))
        head = d.shown(s, area[0], c)[0] or col_name(c)
        now = dict(conds).get(c)
        items = [_("Condition: > 100, <> 5, A*...") + ("   [%s]" % now if now is not None else ""),
                 _("All values of this column")]
        items += ["%s  (%d)" % (v or _("(empty)"), counts[v]) for v in vals[:3000]]
        i = self.ui.choose(_("Filter: %s") % head, items, filterable=True)
        if i is None:
            return
        rest = tuple((k, v) for k, v in conds if k != c)
        if i == 0:
            cond = self.ui.prompt(_("Filter: %s") % head, _("Show rows where the value is:"), now or "",
                                  text=_("Examples: >100   <=5   <>0   Iv*   *street*"))
            if not cond:
                return
            rest += ((c, cond.strip()),)
        elif i > 1:
            v = vals[i - 2]
            rest += ((c, v if v else "="),)
        with d.edit():
            d.set_filter(s, (area, rest))
        s.anchor = None
        if s.r in s.hidden_rows:
            s.r = area[0]
        n = sum(1 for r in range(area[0] + 1, area[2] + 1) if r not in s.hidden_rows)
        self.message(_("Rows shown: %d of %d") % (n, area[2] - area[0]))

    def cmd_filter_off(self):
        s = self.sheet
        with self.doc.edit():
            self.doc.set_filter(s, None)

    def cmd_unique(self):
        t = self._table()
        if t is None:
            return
        with self.doc.edit():
            n = self.doc.unique(self.sheet, *t)
        self.message(_("Repeated rows deleted: %d") % n)

    def cmd_split_text(self):
        s, d = self.sheet, self.doc
        r1, c1, r2, _c2 = d.used(s, s.selection())
        items = [(",", _("comma")), (";", _("semicolon")), (" ", _("space")), ("\t", _("tab")), ("|", "|"), ("-", "-")]
        i = self.ui.choose(_("What separates the parts?"), [n for _k, n in items])
        if i is None:
            return
        sep = items[i][0]
        rows = []
        for r in range(r1, r2 + 1):
            v = d.value(r, c1)
            rows.append([p.strip() for p in (v.split() if sep == " " else v.split(sep))] if isinstance(v, str) else None)
        width = max((len(p) for p in rows if p), default=1)
        busy = any((r, c) in s.cells and s.cells[r, c].v is not None
                   for r in range(r1, r2 + 1) for c in range(c1 + 1, c1 + width))
        if busy and not self.ui.confirm(_("Split text"), _("Cells to the right will be replaced. Continue?"),
                                        default=1, cancel=False):
            return
        with d.edit():
            for r, parts in zip(range(r1, r2 + 1), rows):
                for j, part in enumerate(parts or ()):
                    d.set(s, r, c1 + j, sheetio.csv_cell(part) if part else None)

    def cmd_stats(self):
        s, d = self.sheet, self.doc
        area = d.used(s, d.table_at(s))
        q = range_name(*area)
        rows = [(_("Block"), q)]
        for name, f in ((_("Sum"), "SUM"), (_("Average"), "AVERAGE"), (_("Median"), "MEDIAN"), (_("Minimum"), "MIN"),
                        (_("Maximum"), "MAX"), (_("Standard deviation"), "STDEV"), (_("Numbers"), "COUNT"),
                        (_("Filled cells"), "COUNTA"), (_("Empty cells"), "COUNTBLANK")):
            v = d.engine.evaluate("=%s(%s)" % (f, q), s)
            rows.append((name, "-" if isinstance(v, XlError) else numfmt.show(v)[0]))
        w = max(display_width(n) for n, _v in rows) + 2
        self.ui.message(_("Statistics"), "\n".join(pad(n + ":", w) + v for n, v in rows))

    def cmd_goal(self):
        s, d = self.sheet, self.doc
        cell = s.cells.get((s.r, s.c))
        fields = [{"type": "edit", "name": "f", "label": _("Cell with the formula:"),
                   "value": cell_name(s.r, s.c) if cell is not None and cell.is_formula else ""},
                  {"type": "edit", "name": "goal", "label": _("Should become:"), "value": ""},
                  {"type": "edit", "name": "x", "label": _("By changing the cell:"), "value": ""}]

        def check(v):
            f, x = parse_cell(v["f"]), parse_cell(v["x"])
            if not f or f not in s.cells or not s.cells[f].is_formula:
                return _("The first cell must have a formula")
            if numfmt.parse_number(v["goal"]) is None:
                return _("A number is required")
            if not x or x in s.cells and (s.cells[x].is_formula or isinstance(s.cells[x].v, str)):
                return _("The cell to change must be a number, not a formula")
        r = self.ui.form(_("Goal seek"), fields, check=check, width=56)
        if r is None:
            return
        f, x, goal = parse_cell(r["f"]), parse_cell(r["x"]), numfmt.parse_number(r["goal"])
        found = seek(d, s, f, x, goal)
        if found is None:
            self.message(_("No solution was found"), error=True)
            return
        with d.edit():
            d.set(s, x[0], x[1], Cell(found, s.style(*x)))
        self.message("%s = %s, %s = %s" % (cell_name(*x), numfmt.show(found)[0], cell_name(*f), d.shown(s, *f)[0]))

    def cmd_pivot(self):
        t = self._table()
        if t is None:
            return
        area = t[0]
        s, d = self.sheet, self.doc
        cols = self._heads(area, True)
        nums = [c for c, _n in cols if type(d.value(area[0] + 1, c)) in (int, float)
                and not numfmt.is_date_code(s.style(area[0] + 1, c).fmt)]
        funcs = [("SUM", _("Sum")), ("COUNTA", _("Count")), ("AVERAGE", _("Average")), ("MIN", _("Minimum")),
                 ("MAX", _("Maximum"))]
        r = self.ui.form(_("Pivot table"), [
            {"type": "choice", "name": "rows", "label": _("Rows:"), "value": cols[0][0], "items": cols},
            {"type": "choice", "name": "cols", "label": _("Columns:"), "value": None,
             "items": [(None, _("(nothing)"))] + cols},
            {"type": "choice", "name": "vals", "label": _("Values:"), "value": (nums or [cols[-1][0]])[-1], "items": cols},
            {"type": "choice", "name": "func", "label": _("Function:"), "value": "SUM", "items": funcs}],
            width=56, text=_("The first row of the table has the names of the columns."))
        if r is None:
            return
        rows = pivot(d, s, area, r["rows"], r["cols"], r["vals"], r["func"])
        fmt = s.style(area[0] + 1, r["vals"]).fmt if r["func"] != "COUNTA" else None
        with d.edit():
            new = d.add_sheet(d.free_name(_("Pivot")) if d.find(_("Pivot")) else _("Pivot"))
            for i, row in enumerate(rows):
                for j, v in enumerate(row):
                    edge = i == 0 or i == len(rows) - 1
                    if v is not None:
                        d.set(new, i, j, Cell(v, PLAIN._replace(bold=edge, fmt=fmt if i and j else None)))
            for c in range(len(rows[0])):
                d.fit_width(new, c)
            d.assign(new, "freeze", (1, 1))
        self.message(_("The pivot table is on a new sheet"))

    # ================================================================ sheets
    def _next_sheet(self, step):
        d = self.doc
        d.active = (d.active + step) % len(d.sheets)

    def cmd_next_sheet(self):
        self._next_sheet(1)

    def cmd_prev_sheet(self):
        self._next_sheet(-1)

    def cmd_sheet_list(self):
        d = self.doc
        i = self.ui.choose(_("Sheets"), [s.name for s in d.sheets], d.active)
        if i is not None:
            d.active = i

    def _ask_sheet_name(self, title, value, own=None):
        d, text = self.doc, ""
        while True:
            name = self.ui.prompt(title, _("Name of the sheet:"), value, text=text)
            if name is None:
                return None
            name = value = name.strip()
            text = d.bad_name(name) or (_("There is already such a sheet") if d.find(name) not in (None, own) else "")
            if not text:
                return name

    def cmd_add_sheet(self):
        name = self._ask_sheet_name(_("New sheet"), self.doc.free_name())
        if name:
            with self.doc.edit():
                self.doc.add_sheet(name)

    def cmd_copy_sheet(self):
        with self.doc.edit():
            self.doc.copy_sheet(self.sheet)

    def cmd_rename_sheet(self):
        name = self._ask_sheet_name(_("Rename the sheet"), self.sheet.name, self.sheet)
        if name and name != self.sheet.name:
            with self.doc.edit():
                self.doc.rename(self.sheet, name)

    def cmd_move_sheet(self):
        d = self.doc
        n = self._ask_int(_("Move the sheet"), _("New number of the sheet:"), d.active + 1, 1, len(d.sheets))
        if n:
            with d.edit():
                d.move_sheet(self.sheet, n - 1 - d.active)

    def cmd_delete_sheet(self):
        d = self.doc
        if len(d.sheets) == 1:
            self.message(_("The last sheet cannot be deleted"), error=True)
            return
        if self.sheet.cells and not self.ui.confirm(_("Delete the sheet"), _("Delete the sheet \"%s\"?") % self.sheet.name,
                                                    default=1, cancel=False):
            return
        with d.edit():
            d.delete_sheet(self.sheet)
        self.message(_("The sheet is deleted, Ctrl+Z brings it back"))

    # ================================================================ export
    def cmd_export(self):
        d = self.doc

        def make(ext):
            if ext == ".pdf":
                return self.office.to_pdf(sheetio.dump_xlsx(d), ".xlsx")
            return sheetio.dump_html(d)
        try:
            self.export(_("Export"), ((".html", "HTML"), (".pdf", "PDF, LibreOffice")), make)
        except (FormatError, OSError) as e:
            self.ui.message(_("Export"), readable(e), error=True)

    def reloaded(self, old, new):
        new.active = min(old.active, len(new.sheets) - 1)
        for s in new.sheets:
            o = old.find(s.name)
            if o is not None:
                s.r, s.c, s.top, s.left = o.r, o.c, o.top, o.left

    def leave(self, app):
        if self.edit and not self.finish():
            self.edit = None
        super().leave(app)


def seek(book, sheet, f, x, goal):
    """The value of the cell x that makes the formula in f equal to goal, or None."""
    old = sheet.cells.get(x)

    def g(v):
        sheet.cells[x] = Cell(v)
        book.changed()
        res = book.value(f[0], f[1], sheet)
        if type(res) not in (int, float):
            raise ArithmeticError
        return res - goal
    try:
        start = old.v if old is not None and type(old.v) in (int, float) else 0
        close = 1e-9 * max(1, abs(goal))
        for first in (start, 1, -1, 100, 0.01, 10000):
            a, b = float(first), float(first) * 1.01 + 0.01
            try:
                ya, yb = g(a), g(b)
                for _i in range(100):
                    if abs(yb) <= close:
                        v = float("%.12g" % b)
                        return int(v) if v == int(v) and abs(v) < 1e15 else v
                    if yb == ya:
                        break
                    a, b, ya = b, b - yb * (b - a) / (yb - ya), yb
                    yb = g(b)
            except (ArithmeticError, ValueError):
                continue
        return None
    finally:
        if old is None:
            sheet.cells.pop(x, None)
        else:
            sheet.cells[x] = old
        book.changed()


def pivot(book, sheet, area, row, col, val, func):
    """Rows of the pivot table, with names and totals."""
    from .formula import Arr, order
    r1, _c1, r2, _c2 = area
    data = {}
    for r in range(r1 + 1, r2 + 1):
        if r in sheet.hidden_rows:
            continue

        def key(c):
            if c is None:
                return None
            v = book.value(r, c, sheet)
            return book.shown(sheet, r, c)[0] if numfmt.is_date_code(sheet.style(r, c).fmt) else \
                _("(empty)") if v is None else v.code if isinstance(v, XlError) else v
        data.setdefault(key(row), {}).setdefault(key(col), []).append(book.value(r, val, sheet))
    fn = FUNCS[func].fn

    def total(vals):
        if not vals:
            return None
        try:
            return fn(Arr([vals]))
        except XlError as e:
            return e
    rows = sorted(data, key=order)
    cols = sorted({c for d in data.values() for c in d if c is not None}, key=order)
    head = book.shown(sheet, r1, row)[0]
    if col is None:
        out = [[head, book.shown(sheet, r1, val)[0]]]
        out += [[r, total(data[r][None])] for r in rows]
        out.append([_("Total"), total([v for d in data.values() for v in d[None]])])
        return out
    out = [[head] + [str(c) if not isinstance(c, str) else c for c in cols] + [_("Total")]]
    for r in rows:
        out.append([r] + [total(data[r].get(c)) for c in cols] + [total([v for vs in data[r].values() for v in vs])])
    out.append([_("Total")] + [total([v for d in data.values() for v in d.get(c, ())]) for c in cols] +
               [total([v for d in data.values() for vs in d.values() for v in vs])])
    return out


__all__ = ["Sheets", "seek", "pivot", "TO_LOCAL"]
