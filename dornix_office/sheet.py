"""The workbook: sheets, cells, styles and everything that changes them."""

import datetime
import re
from collections import namedtuple

from ded.i18n import _

from . import numfmt
from .base import FileDoc
from .dates import date_code, fmt_date
from .formula import (MAX_COLS, MAX_ROWS, Engine, FormulaError, XlError, col_name, delocalize, insert_lines,
                      localize, move_block, order, parse, quote_sheet, range_name, rename_sheet, shift)
from .functions import FROM_LOCAL, TO_LOCAL, criterion
from .history import GONE

# color and fill: a name from COLORS or None. extra: what a loaded file had besides (see sheetio)
Style = namedtuple("Style", "fmt bold italic underline align color fill wrap border extra")
PLAIN = Style(None, False, False, False, None, None, None, False, False, None)
COLORS = ["red", "green", "blue", "yellow", "cyan", "magenta", "gray", "white"]

Chart = namedtuple("Chart", "kind title series")            # series: tuple of Series
Series = namedtuple("Series", "name cats vals")              # texts; references as "=Sheet!$A$1:$A$5"
CHART_KINDS = ["column", "bar", "line", "area", "pie"]

DEFAULT_WIDTH = 10


class Cell(namedtuple("Cell", "v style text")):
    """v: a number, bool, text, XlError, "=formula" or None (only a style).
    text: the value begins with "=" but is not a formula."""
    __slots__ = ()

    def __new__(cls, v=None, style=PLAIN, text=False):
        return super().__new__(cls, v, style, text)

    @property
    def is_formula(self):
        return type(self.v) is str and self.v[:1] == "=" and len(self.v) > 1 and not self.text


class Sheet:
    def __init__(self, name):
        self.name = name
        self.cells = {}
        self.widths = {}
        self.col_styles = {}
        self.hidden_rows = frozenset()      # by hand and by the filter
        self.hidden_cols = frozenset()
        self.freeze = (0, 0)                # so many rows and columns stay on the screen
        self.merges = ()                    # (r1, c1, r2, c2)
        self.notes = {}
        self.charts = ()
        self.filter = None                  # ((r1, c1, r2, c2), ((column, condition), ...))
        self.known = {}                     # (r, c): (formula, value) where we cannot calculate, from the file
        self.keep = {}                      # print settings and the like from a loaded file
        # where the user is
        self.r = self.c = 0
        self.anchor = None                  # the other corner of the selection
        self.top = self.left = 0
        self._size = None

    def size(self):
        """(rows, columns) that have something."""
        if self._size is None:
            self._size = (max((k[0] for k in self.cells), default=-1) + 1,
                          max((k[1] for k in self.cells), default=-1) + 1)
        return self._size

    def width(self, c):
        return 0 if c in self.hidden_cols else self.widths.get(c, DEFAULT_WIDTH)

    def style(self, r, c):
        cell = self.cells.get((r, c))
        return cell.style if cell is not None else self.col_styles.get(c, PLAIN)

    def selection(self):
        """(r1, c1, r2, c2)"""
        r, c = self.anchor or (self.r, self.c)
        return min(r, self.r), min(c, self.c), max(r, self.r), max(c, self.c)

    def merged(self, r, c):
        """The merged range with this cell, or None."""
        for m in self.merges:
            if m[0] <= r <= m[2] and m[1] <= c <= m[3]:
                return m
        return None


class Workbook(FileDoc):
    EXT = ".xlsx"
    kind = "sheets"
    local_functions = True      # the office sets it from the settings

    def __init__(self, path=None):
        super().__init__(path)
        self.sheets = (Sheet(_("Sheet%d") % 1),)
        self.active = 0
        self.names = {}             # name in small letters: "=Sheet1!$A$1:$B$5"
        self.labels = {}            # and as it was typed
        self.engine = Engine(self)
        self.csv = None             # how the opened CSV file was written

    @property
    def sheet(self):
        """The sheet on the screen."""
        return self.sheets[self.active]

    def find(self, name):
        name = name.lower()
        for s in self.sheets:
            if s.name.lower() == name:
                return s
        return None

    def is_empty(self):
        return not any(s.cells or s.charts for s in self.sheets)

    def place(self):
        s = self.sheet
        return self.active, s.r, s.c, s.anchor

    def go(self, place):
        self.active = min(place[0], len(self.sheets) - 1)
        s = self.sheet
        s.r, s.c, s.anchor = place[1:]

    def changed(self):
        self.engine.clear()
        for s in self.sheets:
            s._size = None

    # ================================================================ files
    def load(self, data, ext):
        from . import sheetio
        sheetio.load(self, data, ext)
        self.active = min(self.active, len(self.sheets) - 1)
        self.changed()

    def dump(self, ext):
        from . import sheetio
        return sheetio.dump(self, ext)

    def losses(self, ext):
        if ext in (".csv", ".tsv"):
            s = self.sheet
            more = len(self.sheets) > 1
            formulas = any(c.is_formula for c in s.cells.values())
            fancy = any(c.style.bold or c.style.italic or c.style.underline or c.style.color or c.style.fill
                        for c in s.cells.values()) or s.charts
            if more:
                return _("This format keeps only the values of one sheet: \"%s\".") % s.name
            if formulas or fancy:
                return _("This format keeps only values, without formulas, colors and charts.")
        if ext == ".ods" and any(s.charts for s in self.sheets):
            return _("Charts are not written to ODS.")
        return None

    # ================================================================ values
    def value(self, r, c, sheet=None):
        return self.engine.value(sheet or self.sheet, r, c)

    def shown(self, sheet, r, c, width=None):
        """(text, color, value) of a cell as it is on the screen."""
        cell = sheet.cells.get((r, c))
        if cell is None or cell.v is None:
            return "", None, None
        v = self.engine.value(sheet, r, c)
        if isinstance(v, XlError):
            return v.code, "red", v
        text, color = numfmt.show(v, cell.style.fmt, width)
        return text, color, v

    def _names(self):
        from ded.i18n import get_language
        return TO_LOCAL[get_language()] if self.local_functions else {}

    def _comma(self):
        return self.local_functions and numfmt.decimal_mark() == ","

    def source(self, r, c, sheet=None):
        """The content of a cell for editing."""
        cell = (sheet or self.sheet).cells.get((r, c))
        if cell is None or cell.v is None:
            return ""
        if cell.is_formula:
            return localize(cell.v, self._names(), self._comma())
        v = cell.v
        if isinstance(v, XlError):
            return v.code
        if isinstance(v, str):
            # what would be read as something else gets an apostrophe, as in Excel
            return "'" + v if cell.text or v[:1] in ("=", "'") or numfmt.parse_input(v)[0] != v else v
        if cell.style.fmt and numfmt.is_date_code(cell.style.fmt) and not isinstance(v, bool) and "[" not in cell.style.fmt:
            try:
                d = numfmt.from_serial(v)
            except ValueError:
                return numfmt.precise(v)
            clock = d.strftime("%H:%M:%S" if d.second else "%H:%M")
            if 0 < v < 1:
                return clock
            return fmt_date(d) + (" " + clock if v != int(v) else "")
        if cell.style.fmt and "%" in cell.style.fmt and not isinstance(v, bool):
            return numfmt.precise(float("%.13g" % (v * 100))) + "%"
        return numfmt.precise(v)

    def read_formula(self, text):
        """A typed formula in its stored form. Raises FormulaError."""
        out = delocalize(text.strip(), FROM_LOCAL, self._comma())
        opened = out.count("(") - out.count(")")
        if opened > 0 and out.count('"') % 2 == 0:      # =SUM(A1:A5 - Excel adds the bracket too
            try:
                parse(out + ")" * opened)
                out += ")" * opened
            except FormulaError:
                pass
        parse(out)
        return out

    def _likely_format(self, node, sheet):
        """=TODAY() is shown as a date, a sum of money as money."""
        kind = node[0]
        if kind == "cell" or kind == "range":
            s = sheet if node[1] is None else self.find(node[1])
            return s.style(node[2], node[3]).fmt if s is not None else None
        if kind == "bin" and node[1] in "+-":
            a, b = (self._likely_format(n, sheet) for n in node[2:4])
            if node[1] == "-" and a and b and numfmt.is_date_code(a) and numfmt.is_date_code(b):
                return None if "h" not in a else "[h]:mm"
            return a or b
        if kind == "bin" and node[1] in "*/":
            a, b = (self._likely_format(n, sheet) for n in node[2:4])
            money = [f for f in (a, b) if f and '"' in f and not numfmt.is_date_code(f)]
            return money[0] if len(money) == 1 else None
        if kind == "neg":
            return self._likely_format(node[1], sheet)
        if kind == "call":
            name, args = node[1:]
            if name in ("TODAY", "DATE", "EDATE", "EOMONTH", "WORKDAY", "DATEVALUE"):
                return date_code()
            if name == "NOW":
                return date_code() + " hh:mm"
            if name in ("TIME", "TIMEVALUE"):
                return "hh:mm"
            if name in ("PMT", "PV", "FV", "IPMT", "PPMT", "NPV", "SLN", "DDB", "SYD"):
                return numfmt.currency_code()
            if name in ("IRR", "RATE", "XIRR", "EFFECT"):
                return "0.00%"
            if args and args[0] and name in ("SUM", "MIN", "MAX", "AVERAGE", "MEDIAN", "SUBTOTAL", "SUMIFS", "ROUND"):
                return self._likely_format(args[1 if name == "SUBTOTAL" else 0], sheet)
        return None

    def typed(self, text, style=PLAIN, sheet=None):
        """What was typed as a Cell; the style may get a number format. Raises FormulaError."""
        if style.fmt == "@" and not text.startswith("="):
            return Cell(text or None, style, text.startswith("="))
        if text.startswith("=") and len(text) > 1:
            f = self.read_formula(text)
            if style.fmt is None:
                style = style._replace(fmt=self._likely_format(parse(f), sheet or self.sheet))
            return Cell(f, style)
        v, fmt = numfmt.parse_input(text)
        if fmt and (style.fmt in (None, "General") or numfmt.is_date_code(fmt) != numfmt.is_date_code(style.fmt)):
            style = style._replace(fmt=fmt)
        if type(v) in (int, float) and fmt is None and style.fmt and style.fmt.endswith("%") and "%" not in text:
            v = float("%.15g" % (v / 100))              # 15 typed into a percent cell is 15%
        return Cell(v, style, isinstance(v, str) and v.startswith("="))

    # ================================================================ changing cells
    # All of these are called inside of "with book.edit():"
    def set(self, sheet, r, c, cell):
        if cell is not None and cell.v is None and cell.style == sheet.col_styles.get(c, PLAIN):
            cell = None
        self.put(sheet.cells, (r, c), GONE if cell is None else cell)

    def type_in(self, sheet, r, c, text):
        self.set(sheet, r, c, self.typed(text, sheet.style(r, c), sheet))

    def clear_range(self, sheet, area, values=True, styles=False):
        for (r, c) in self.filled(sheet, area):
            cell = sheet.cells[r, c]
            self.set(sheet, r, c, Cell(None if values else cell.v, PLAIN if styles else cell.style,
                                       cell.text and not values))
            if values and (r, c) in sheet.notes:
                self.put(sheet.notes, (r, c), GONE)
        if styles and area[0] == 0 and area[2] == MAX_ROWS - 1:
            for c in [c for c in sheet.col_styles if area[1] <= c <= area[3]]:
                self.put(sheet.col_styles, c, GONE)

    def filled(self, sheet, area):
        """Places of the cells in the area that exist, line by line."""
        r1, c1, r2, c2 = area
        if (r2 - r1 + 1) * (c2 - c1 + 1) < len(sheet.cells):
            return [(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1) if (r, c) in sheet.cells]
        return sorted(k for k in sheet.cells if r1 <= k[0] <= r2 and c1 <= k[1] <= c2)

    def used(self, sheet, area):
        """The area cut to the part of the sheet that has cells (at least one cell)."""
        h, w = sheet.size()
        r1, c1, r2, c2 = area
        return r1, c1, max(r1, min(r2, h - 1)), max(c1, min(c2, w - 1))

    def restyle(self, sheet, area, **changes):
        """Change the look of cells, also of empty ones. A whole column gets a style of its own."""
        r1, c1, r2, c2 = area
        if r1 == 0 and r2 == MAX_ROWS - 1:
            c2 = min(c2, max(sheet.size()[1], c1) + 50)
            for c in range(c1, c2 + 1):
                self.put(sheet.col_styles, c, sheet.col_styles.get(c, PLAIN)._replace(**changes))
            keys = self.filled(sheet, area)
        else:
            c2 = min(c2, max(sheet.size()[1] - 1, c1)) if c2 == MAX_COLS - 1 else c2
            keys = [(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]
        for r, c in keys:
            cell = sheet.cells.get((r, c)) or Cell(None, sheet.col_styles.get(c, PLAIN))
            self.set(sheet, r, c, cell._replace(style=cell.style._replace(**changes)))

    def set_width(self, sheet, c, width):
        self.put(sheet.widths, c, GONE if width == DEFAULT_WIDTH else width)

    def fit_width(self, sheet, c):
        """The width that shows everything in the column."""
        from ded.textutil import display_width
        w = 0
        for (r, cc) in sheet.cells:
            if cc == c and not sheet.merged(r, c):
                w = max(w, display_width(self.shown(sheet, r, c)[0]))
        self.set_width(sheet, c, max(4, min(w + 1, 60)) if w else DEFAULT_WIDTH)

    # ---------------------------------------------------------------- rows and columns
    def _rewrite_all(self, change):
        """change(formula, name of its sheet) for every formula, name and chart."""
        for s in self.sheets:
            for key, cell in list(s.cells.items()):
                if cell.is_formula:
                    new = change(cell.v, s.name)
                    if new != cell.v:
                        self.put(s.cells, key, cell._replace(v=new))
            charts = tuple(ch._replace(series=tuple(Series(*[change(t, s.name) for t in q]) for q in ch.series))
                           for ch in s.charts)
            if charts != s.charts:
                self.assign(s, "charts", charts)
        for name, target in list(self.names.items()):
            self.put(self.names, name, change(target, ""))

    def insert(self, sheet, rows, at, n):
        """Insert n rows (or columns) before "at"; n < 0 deletes them."""
        h, w = sheet.size()
        if n > 0 and (h if rows else w) + n > (MAX_ROWS if rows else MAX_COLS):
            raise ValueError(_("There is no more room on the sheet"))
        gone = range(at, at - n) if n < 0 else ()

        def new(i):
            return i if i < at else None if i in gone else i + n

        def move(d):
            out = {}
            for (r, c), v in d.items():
                k = new(r if rows else c)
                if k is not None:
                    out[(k, c) if rows else (r, k)] = v
            return out

        def line(d):
            return {new(i): v for i, v in d.items() if new(i) is not None}
        style_from = at - 1
        cells = move(sheet.cells)
        if n > 0 and style_from >= 0 and n <= 1000:     # new lines look like the one before
            for (r, c), cell in list(sheet.cells.items()):
                if (r if rows else c) == style_from and cell.style != PLAIN:
                    for i in range(at, at + n):
                        cells[(i, c) if rows else (r, i)] = Cell(None, cell.style)
        self.assign(sheet, "cells", cells)
        self.assign(sheet, "notes", move(sheet.notes))
        if rows:
            self.assign(sheet, "hidden_rows", frozenset(line(dict.fromkeys(sheet.hidden_rows))))
        else:
            self.assign(sheet, "widths", line(sheet.widths))
            self.assign(sheet, "col_styles", line(sheet.col_styles))
            self.assign(sheet, "hidden_cols", frozenset(line(dict.fromkeys(sheet.hidden_cols))))
        from .formula import _slide
        k = 0 if rows else 1

        def area(a):
            ends = _slide(a[k], a[k + 2], at, n)
            if ends is None:
                return None
            a = list(a)
            a[k], a[k + 2] = ends
            return tuple(a)
        merges = tuple(m for m in map(area, sheet.merges) if m and m[:2] != m[2:])
        self.assign(sheet, "merges", merges)
        if sheet.filter:
            place = area(sheet.filter[0])
            self.assign(sheet, "filter", place and (place, tuple(
                (c if rows else new(c), cond) for c, cond in sheet.filter[1] if rows or new(c) is not None)))
        self._rewrite_all(lambda f, home: insert_lines(f, home, sheet.name, rows, at, n))

    # ---------------------------------------------------------------- copying
    def copy_block(self, sheet, area):
        """What Ctrl+C remembers for programs of the office."""
        r1, c1, r2, c2 = self.used(sheet, area)
        shown = [r for r in range(r1, r2 + 1) if r not in sheet.hidden_rows]
        return {"kind": "cells", "sheet": sheet, "book": self, "area": (r1, c1, r2, c2),
                "cells": [[sheet.cells.get((r, c)) or Cell(None, sheet.col_styles.get(c, PLAIN))
                           for c in range(c1, c2 + 1)] for r in shown],
                "values": [[self.value(r, c, sheet) for c in range(c1, c2 + 1)] for r in shown],
                "from": [(r, c1) for r in shown]}

    def paste_block(self, sheet, r, c, block, area=None, what="all"):
        """what: all, values, styles or turn (rows become columns). Return the filled area."""
        rows = block["cells"]
        vals = block["values"]
        src = block["from"]
        h, w = len(rows), len(rows[0])
        turn = what == "turn"
        H, W = (w, h) if turn else (h, w)
        times_r = times_c = 1
        if area:                        # one row pasted into twenty selected ones fills them all
            ah, aw = area[2] - area[0] + 1, area[3] - area[1] + 1
            if ah % H == 0 and aw % W == 0 and ah < MAX_ROWS and aw < MAX_COLS:
                times_r, times_c = ah // H, aw // W
        if r + H * times_r > MAX_ROWS or c + W * times_c > MAX_COLS:
            raise ValueError(_("There is no more room on the sheet"))
        for a in range(times_r):
            for b in range(times_c):
                for i in range(h):
                    for j in range(w):
                        rr, cc = (r + a * H + j, c + b * W + i) if turn else (r + a * H + i, c + b * W + j)
                        cell = rows[i][j]
                        if what == "values":
                            old = sheet.style(rr, cc)
                            if old.fmt is None and cell.style.fmt:
                                old = old._replace(fmt=cell.style.fmt)
                            v = vals[i][j]
                            cell = Cell(v, old, isinstance(v, str) and v.startswith("="))
                        elif what == "styles":
                            old = sheet.cells.get((rr, cc)) or Cell()
                            cell = old._replace(style=cell.style)
                        elif cell.is_formula:
                            cell = cell._replace(v=shift(cell.v, rr - src[i][0], cc - src[i][1] - j))
                        self.set(sheet, rr, cc, cell)
        return r, c, r + H * times_r - 1, c + W * times_c - 1

    def move(self, sheet, area, target, r, c):
        """Cut and paste: formulas that look at the moved cells follow them."""
        r1, c1, r2, c2 = self.used(sheet, area)
        dr, dc = r - r1, c - c1
        if r2 + dr >= MAX_ROWS or c2 + dc >= MAX_COLS:
            raise ValueError(_("There is no more room on the sheet"))
        block = {k: sheet.cells[k] for k in self.filled(sheet, (r1, c1, r2, c2))}
        notes = {k: v for k, v in sheet.notes.items() if r1 <= k[0] <= r2 and c1 <= k[1] <= c2}
        for k in block:
            self.put(sheet.cells, k, GONE)
        for k in notes:
            self.put(sheet.notes, k, GONE)
        for i in range(r1, r2 + 1):
            for j in range(c1, c2 + 1):
                self.put(target.cells, (i + dr, j + dc), block.get((i, j), GONE))
        for (i, j), text in notes.items():
            self.put(target.notes, (i + dr, j + dc), text)
        if target is sheet:
            self._rewrite_all(lambda f, home: move_block(f, home, sheet.name, (r1, c1, r2, c2), dr, dc))
        return r1 + dr, c1 + dc, r2 + dr, c2 + dc

    def paste_text(self, sheet, r, c, text):
        """Lines and tabs from another program."""
        lines = text.replace("\r\n", "\n").split("\n")
        if len(lines) > 1 and lines[-1] == "":
            lines.pop()
        width = 1
        for i, line in enumerate(lines[:MAX_ROWS - r]):
            parts = line.split("\t")
            width = max(width, len(parts))
            for j, part in enumerate(parts[:MAX_COLS - c]):
                style = sheet.style(r + i, c + j)
                try:
                    cell = self.typed(part, style, sheet)
                except FormulaError:
                    cell = Cell(part, style, True)
                self.set(sheet, r + i, c + j, cell)
        return r, c, r + len(lines) - 1, c + width - 1

    # ---------------------------------------------------------------- filling
    def fill(self, sheet, area, down=True, copy=False):
        """Continue what the selection begins with: 1, 2 -> 3, 4; Monday -> Tuesday; formulas move."""
        r1, c1, r2, c2 = area
        for line in range(c1, c2 + 1) if down else range(r1, r2 + 1):
            keys = [(r, line) for r in range(r1, r2 + 1)] if down else [(line, c) for c in range(c1, c2 + 1)]
            n = len(keys)
            while n > 1 and (sheet.cells.get(keys[n - 1]) is None or sheet.cells[keys[n - 1]].v is None):
                n -= 1
            if n == len(keys):
                n = 1               # everything is filled: repeat the first cell, as Ctrl+D does
            seed = [sheet.cells.get(k) or Cell() for k in keys[:n]]
            nxt = None if copy else _series(seed)
            for i in range(n, len(keys)):
                src = seed[i % n]
                if nxt is not None:
                    v = nxt(i)
                    cell = src._replace(v=v)
                elif src.is_formula:
                    k0 = keys[i % n]
                    cell = src._replace(v=shift(src.v, keys[i][0] - k0[0], keys[i][1] - k0[1]))
                else:
                    cell = src
                self.set(sheet, keys[i][0], keys[i][1], cell)

    # ---------------------------------------------------------------- tables
    def region(self, sheet, r, c):
        """The filled block around a cell."""
        cells = sheet.cells

        def full(r1, c1, r2, c2):
            return any((k in cells and cells[k].v is not None)
                       for k in ((i, j) for i in range(r1, r2 + 1) for j in range(c1, c2 + 1)))
        h, w = sheet.size()
        r1, c1, r2, c2 = r, c, r, c
        grown = True
        while grown:
            grown = False
            if r1 > 0 and full(r1 - 1, max(0, c1 - 1), r1 - 1, c2 + 1):
                r1 -= 1
                grown = True
            if r2 < h - 1 and full(r2 + 1, max(0, c1 - 1), r2 + 1, c2 + 1):
                r2 += 1
                grown = True
            if c1 > 0 and full(r1, c1 - 1, r2, c1 - 1):
                c1 -= 1
                grown = True
            if c2 < w - 1 and full(r1, c2 + 1, r2, c2 + 1):
                c2 += 1
                grown = True
        return r1, c1, r2, c2

    def table_at(self, sheet):
        """The selection, or the block around the cursor if one cell is selected."""
        area = sheet.selection()
        return self.region(sheet, sheet.r, sheet.c) if area[:2] == area[2:] else self.used(sheet, area)

    def has_heads(self, sheet, area):
        """Is the first row a row of names? Texts above numbers, or texts in another style."""
        r1, c1, r2, c2 = area
        if r2 == r1:
            return False
        first = [self.value(r1, c, sheet) for c in range(c1, c2 + 1)]
        if not all(isinstance(v, str) or v is None for v in first) or not any(first):
            return False
        second = [self.value(r1 + 1, c, sheet) for c in range(c1, c2 + 1)]
        return any(not isinstance(v, str) and v is not None for v in second) or \
            sheet.style(r1, c1).bold and not sheet.style(r1 + 1, c1).bold or bool(
                sheet.filter and sheet.filter[0][:2] == (r1, c1))

    def sort(self, sheet, area, keys, heads):
        """keys: [(column, descending)]. Empty cells go last, as in Excel."""
        r1, c1, r2, c2 = area
        if heads:
            r1 += 1
        rows = list(range(r1, r2 + 1))
        for col, down in reversed(keys):
            def key(r, col=col):
                v = self.value(r, col, sheet)
                return (3, 0) if isinstance(v, XlError) else order(v)
            full = [r for r in rows if self.value(r, col, sheet) not in (None, "")]
            empty = [r for r in rows if self.value(r, col, sheet) in (None, "")]
            rows = sorted(full, key=key, reverse=down) + empty
        old = {(r, c): sheet.cells.get((r, c)) for r in rows for c in range(c1, c2 + 1)}
        notes = {k: v for k, v in sheet.notes.items() if r1 <= k[0] <= r2 and c1 <= k[1] <= c2}
        for k in notes:
            self.put(sheet.notes, k, GONE)
        for i, src in enumerate(rows):
            r = r1 + i
            for c in range(c1, c2 + 1):
                cell = old[src, c]
                if cell is not None and cell.is_formula and r != src:
                    cell = cell._replace(v=shift(cell.v, r - src, 0))
                self.set(sheet, r, c, cell)
                if (src, c) in notes:
                    self.put(sheet.notes, (r, c), notes[src, c])

    def unique(self, sheet, area, heads):
        """Delete repeated rows inside the area. Return how many."""
        r1, c1, r2, c2 = area
        if heads:
            r1 += 1
        seen, keep = set(), []
        for r in range(r1, r2 + 1):
            row = tuple(order(v) if not isinstance(v, XlError) else v.code
                        for v in (self.value(r, c, sheet) for c in range(c1, c2 + 1)))
            if row not in seen:
                seen.add(row)
                keep.append([(r, sheet.cells.get((r, c))) for c in range(c1, c2 + 1)])
        for i in range(r2 - r1 + 1):
            for j in range(c2 - c1 + 1):
                src, cell = keep[i][j] if i < len(keep) else (0, None)
                if cell is not None and cell.is_formula and src != r1 + i:
                    cell = cell._replace(v=shift(cell.v, r1 + i - src, 0))
                self.set(sheet, r1 + i, c1 + j, cell)
        return r2 - r1 + 1 - len(keep)

    def set_filter(self, sheet, value):
        """Show only the rows that fit; None switches the filter off."""
        shown = set()
        if sheet.filter:
            r1, _c1, r2, _c2 = sheet.filter[0]
            shown = {r for r in sheet.hidden_rows if r1 < r <= r2}
        self.assign(sheet, "filter", value)
        hidden = set(sheet.hidden_rows) - shown
        if value:
            (r1, _c1, r2, _c2), conds = value
            tests = [(c, criterion(cond)) for c, cond in conds]
            for r in range(r1 + 1, r2 + 1):
                if not all(t(self.value(r, c, sheet)) or cond_text(t, self.shown(sheet, r, c)[0]) for c, t in tests):
                    hidden.add(r)
        self.assign(sheet, "hidden_rows", frozenset(hidden))

    # ---------------------------------------------------------------- sheets
    def free_name(self, base=None):
        n = len(self.sheets) + 1 if base is None else 2
        while True:
            name = _("Sheet%d") % n if base is None else "%s (%d)" % (base[:26], n)
            if self.find(name) is None:
                return name
            n += 1

    @staticmethod
    def bad_name(name):
        """Why this cannot be a name of a sheet (the rules are Excel's), or None."""
        if not name.strip():
            return _("Type a name")
        if len(name) > 31:
            return _("The name is longer than 31 characters")
        if re.search(r"[\[\]:*?/\\]", name) or name[0] == "'" or name[-1] == "'":
            return _("These characters are not allowed: [ ] : * ? / \\ '")
        return None

    def add_sheet(self, name=None, at=None):
        s = Sheet(name or self.free_name())
        at = self.active + 1 if at is None else at
        self.assign(self, "sheets", self.sheets[:at] + (s,) + self.sheets[at:])
        self.active = at
        return s

    def copy_sheet(self, sheet):
        new = self.add_sheet(self.free_name(sheet.name))
        for attr in ("widths", "col_styles", "notes", "keep"):
            setattr(new, attr, dict(getattr(sheet, attr)))
        for attr in ("hidden_rows", "hidden_cols", "freeze", "merges", "filter"):
            setattr(new, attr, getattr(sheet, attr))
        new.cells = {k: c._replace(v=rename_sheet(c.v, sheet.name, new.name)) if c.is_formula else c
                     for k, c in sheet.cells.items()}
        new.charts = tuple(ch._replace(series=tuple(Series(*[rename_sheet(t, sheet.name, new.name) for t in q])
                                                    for q in ch.series)) for ch in sheet.charts)
        return new

    def delete_sheet(self, sheet):
        self.assign(self, "sheets", tuple(s for s in self.sheets if s is not sheet))
        self.active = min(self.active, len(self.sheets) - 1)
        self._rewrite_all(lambda f, _home: rename_sheet(f, sheet.name, None))

    def rename(self, sheet, name):
        old = sheet.name
        self.assign(sheet, "name", name)
        self._rewrite_all(lambda f, _home: rename_sheet(f, old, name))

    def move_sheet(self, sheet, step):
        i = self.sheets.index(sheet)
        j = max(0, min(i + step, len(self.sheets) - 1))
        rest = [s for s in self.sheets if s is not sheet]
        self.assign(self, "sheets", tuple(rest[:j] + [sheet] + rest[j:]))
        self.active = j

    def set_name(self, label, target):
        key = label.lower()
        self.put(self.labels, key, GONE if target is None else label)
        self.put(self.names, key, GONE if target is None else target)

    @staticmethod
    def bad_label(label):
        """Why this cannot be a name of a range, or None."""
        from .formula import parse_cell
        if not re.match(r"[^\W\d][\w.]*$", label) or parse_cell(label) or label.upper() in ("TRUE", "FALSE", "R", "C"):
            return _("A name starts with a letter, has no spaces and does not look like a cell")
        return None

    # ---------------------------------------------------------------- charts and texts
    def make_chart(self, sheet, area, kind, title="", by_rows=None):
        """A chart of a table: names in the first row and column are found by themselves."""
        r1, c1, r2, c2 = self.used(sheet, area)

        def text(r, c):
            return isinstance(self.value(r, c, sheet), str) or self.value(r, c, sheet) is None or \
                numfmt.is_date_code(sheet.style(r, c).fmt)
        head_col = c2 > c1 and all(text(r, c1) for r in range(r1 + (r2 > r1), r2 + 1))
        head_row = r2 > r1 and all(isinstance(self.value(r1, c, sheet), str) or self.value(r1, c, sheet) is None
                                   for c in range(c1 + head_col, c2 + 1))
        if not head_row and r2 > r1 and c2 > c1 and head_col and self.value(r1, c1, sheet) is None:
            head_row = True             # years above the columns
        a, b = r1 + head_row, c1 + head_col
        if by_rows is None:
            by_rows = c2 - b > r2 - a
        q = quote_sheet(sheet.name) + "!"

        def ref(*area_):
            p = [("$%s$%d" % (col_name(c), r + 1)) for r, c in (area_[:2], area_[2:])]
            return "=" + q + (p[0] if area_[:2] == area_[2:] else ":".join(p))
        series = []
        if by_rows:
            for r in range(a, r2 + 1):
                series.append(Series(ref(r, c1, r, c1) if head_col else "", ref(r1, b, r1, c2) if head_row else "",
                                     ref(r, b, r, c2)))
        else:
            for c in range(b, c2 + 1):
                series.append(Series(ref(r1, c, r1, c) if head_row else "", ref(a, c1, r2, c1) if head_col else "",
                                     ref(a, c, r2, c)))
        return Chart(kind, title, tuple(series[:1] if kind == "pie" else series))

    def chart_data(self, sheet, chart):
        """([names of points], [(name of the series, [numbers or None])])"""
        def cells(ref):
            """Values with their formats."""
            if not ref.startswith("="):
                return [ref] if ref else []
            node = _area_of(self, sheet, ref)
            if node is None:
                return []
            s, r1, c1, r2, c2 = node
            return [self.shown(s, r, c)[0] for r in range(r1, min(r2, r1 + 5000) + 1)
                    for c in range(c1, min(c2, c1 + 5000) + 1)]
        cats, out = [], []
        for i, q in enumerate(chart.series):
            name = (cells(q.name) or [""])[0] or _("Series %d") % (i + 1)
            node = _area_of(self, sheet, q.vals)
            if node is None:
                out.append((name, []))
                continue
            s, r1, c1, r2, c2 = node
            nums = [self.value(r, c, s) for r in range(r1, min(r2, r1 + 5000) + 1)
                    for c in range(c1, min(c2, c1 + 5000) + 1)]
            out.append((name, [v if type(v) in (int, float) else None for v in nums]))
            if q.cats and not cats:
                cats = cells(q.cats)
        n = max([len(v) for _n, v in out] or [0])
        cats = [cats[i] if i < len(cats) and cats[i] else str(i + 1) for i in range(n)]
        return cats, out

    def rows_text(self, sheet, area=None):
        """[[text]] of the visible cells as they are shown."""
        if area is None:
            h, w = sheet.size()
            area = 0, 0, h - 1, w - 1
        r1, c1, r2, c2 = area
        return [[self.shown(sheet, r, c)[0] for c in range(c1, c2 + 1) if c not in sheet.hidden_cols]
                for r in range(r1, r2 + 1) if r not in sheet.hidden_rows]

    def aligned(self, sheet, area):
        """Which columns of the area are numbers and go to the right."""
        r1, c1, r2, c2 = area
        out = []
        for c in range(c1, c2 + 1):
            if c in sheet.hidden_cols:
                continue
            kinds = [type(self.value(r, c, sheet)) in (int, float) for r in range(r1, r2 + 1)
                     if self.value(r, c, sheet) is not None]
            out.append(sum(kinds) * 2 > len(kinds))
        return out


def cond_text(test, text):
    """A filter finds a date or money also by what is seen on the screen."""
    return bool(text) and test(text) and test("\0") is False


def _area_of(book, sheet, ref):
    """(sheet, r1, c1, r2, c2) of "=Sheet1!$A$1:$A$5", or None."""
    try:
        node = parse(ref)
    except FormulaError:
        return None
    if node[0] not in ("cell", "range"):
        return None
    s = sheet if node[1] is None else book.find(node[1])
    if s is None:
        return None
    r1, c1, r2, c2 = node[2:] if node[0] == "range" else node[2:] * 2
    h, w = s.size()
    if r2 == MAX_ROWS - 1:
        r2 = max(h - 1, r1)
    if c2 == MAX_COLS - 1:
        c2 = max(w - 1, c1)
    return s, r1, c1, r2, c2


def _series(seed):
    """A function that continues the cells, or None: copy them."""
    vals = [c.v for c in seed]
    n = len(vals)
    if any(c.is_formula for c in seed) or not vals or vals[0] is None:
        return None
    if all(type(v) in (int, float) for v in vals):
        date = numfmt.is_date_code(seed[0].style.fmt)
        if n == 1:
            return (lambda i: vals[0] + i) if date and vals[0] >= 1 else None
        steps = [b - a for a, b in zip(vals, vals[1:])]
        if date and n == 2 and 28 <= steps[0] <= 31:        # 31.01, 28.02 -> month by month
            a, b = (numfmt.from_serial(v).date() for v in vals)
            if a.day == b.day:
                from .widgets import add_months
                return lambda i: numfmt.to_serial(add_months(a, i))
        step = (vals[-1] - vals[0]) / (n - 1)
        step = int(step) if step == int(step) and all(type(v) is int for v in vals) else step
        return lambda i: vals[0] + step * i if type(step) is int else float("%.14g" % (vals[0] + step * i))
    if all(isinstance(v, str) for v in vals):
        for names in _lists():
            low = [x.lower() for x in names]
            if all(v.lower() in low for v in vals):
                first = low.index(vals[0].lower())
                step = low.index(vals[1].lower()) - first if n > 1 else 1

                def name(i):
                    s = names[(first + step * i) % len(names)]
                    return s.upper() if vals[0].isupper() and len(vals[0]) > 1 else \
                        s.lower() if vals[0].islower() else s
                return name
        parts = [re.match(r"(.*?)(\d+)(\D*)$", v, re.S) for v in vals]
        if all(parts) and len({(m.group(1), m.group(3)) for m in parts}) == 1:
            nums = [int(m.group(2)) for m in parts]
            step = nums[1] - nums[0] if n > 1 else 1
            m = parts[0]
            return lambda i: "%s%s%s" % (m.group(1), str(abs(nums[0] + step * i)).zfill(
                len(m.group(2)) if m.group(2).startswith("0") else 1), m.group(3))
    return None


def _lists():
    return [_("Monday Tuesday Wednesday Thursday Friday Saturday Sunday").split(), _("Mo Tu We Th Fr Sa Su").split(),
            _("January February March April May June July August September October November December").split()]


def framed(rows, right=(), heads=True, style="─│┌┬┐├┼┤└┴┘"):
    """A table drawn with frames, for the text editor and the printer."""
    from ded.textutil import display_width
    if not rows:
        return ""
    n = max(map(len, rows))
    rows = [[c.replace("\n", " ") for c in r] + [""] * (n - len(r)) for r in rows]
    w = [max(display_width(r[i]) for r in rows) for i in range(n)]
    h, v = style[0], style[1]

    def rule(a, b, c):
        return a + b.join(h * (x + 2) for x in w) + c

    def line(r, head=False):
        out = []
        for i, cell in enumerate(r):
            gap = " " * (w[i] - display_width(cell))
            out.append(" " + (gap + cell if i < len(right) and right[i] and not head else cell + gap) + " ")
        return v + v.join(out) + v
    out = [rule(style[2], style[3], style[4])]
    for i, r in enumerate(rows):
        out.append(line(r, heads and i == 0))
        if heads and i == 0 and len(rows) > 1:
            out.append(rule(style[5], style[6], style[7]))
    out.append(rule(style[8], style[9], style[10]))
    return "\n".join(out)


def today_serial():
    return numfmt.to_serial(datetime.date.today())


__all__ = ["Workbook", "Sheet", "Cell", "Style", "PLAIN", "COLORS", "Chart", "Series", "CHART_KINDS", "framed",
           "range_name"]
