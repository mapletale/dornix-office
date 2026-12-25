"""Database: a list and a card of every record, filters, reports."""

import csv
import datetime
import io
import os

from ded.i18n import N_, _
from ded.textutil import display_width
from ded.ui import LineEdit, _wrap, clip

from . import formats, numfmt
from .base import FormatError, OfficeApp, ext_of
from .cards import OPS, TYPES, Cards, Field, clean_name, op_names, total_names, type_names, yes
from .formula import FormulaError
from .sheet import framed
from .widgets import CLICK, pad


def samples():
    """[(name, fields)] of ready databases."""
    F = Field
    return [
        (_("Empty"), [F(name=_("Name"))]),
        (_("Things at home"), [
            F(name=_("Thing")), F(name=_("Room"), type="choice", choices=(_("Kitchen"), _("Living room"), _("Bedroom"), _("Storeroom"))),
            F(name=_("Bought"), type="date"), F(name=_("Price"), type="money"), F(name=_("Count"), type="number", default="1"),
            F(name=_("Cost"), type="formula", formula="[%s]*[%s]" % (_("Price"), _("Count")), digits=2),
            F(name=_("Warranty until"), type="date"), F(name=_("Notes"), type="memo")]),
        (_("Library"), [
            F(name=_("Title")), F(name=_("Author")), F(name=_("Year"), type="number"),
            F(name=_("Genre"), type="choice", choices=(_("Novel"), _("Detective"), _("Fantasy"), _("Science"), _("Poetry"), _("Children"))),
            F(name=_("Read"), type="bool"), F(name=_("Mark"), type="number"), F(name=_("Lent to")), F(name=_("Notes"), type="memo")]),
        (_("Income and spending"), [
            F(name=_("Date"), type="date", default="="), F(name=_("What")),
            F(name=_("Category"), type="choice", choices=(_("Food"), _("Home"), _("Transport"), _("Health"), _("Clothes"), _("Leisure"), _("Salary"))),
            F(name=_("Income"), type="money"), F(name=_("Spending"), type="money"), F(name=_("Notes"), type="memo")]),
        (_("Customers and orders"), [
            F(name=_("Number"), type="number"), F(name=_("Date"), type="date", default="="), F(name=_("Customer")), F(name=_("Phone")),
            F(name=_("Order")), F(name=_("Sum"), type="money"), F(name=_("Paid"), type="money"),
            F(name=_("Left to pay"), type="formula", formula="[%s]-[%s]" % (_("Sum"), _("Paid")), digits=2),
            F(name=_("Status"), type="choice", choices=(_("new"), _("in work"), _("ready"), _("closed"))), F(name=_("Notes"), type="memo")]),
        (_("Members of a club"), [
            F(name=_("Last name")), F(name=_("First name")), F(name=_("Birthday"), type="date"), F(name=_("Phone")), F(name=_("Email")),
            F(name=_("Joined"), type="date", default="="), F(name=_("Fee is paid"), type="bool"), F(name=_("Notes"), type="memo")]),
        (_("Recipes"), [
            F(name=_("Dish")), F(name=_("Kind"), type="choice", choices=(_("soup"), _("main course"), _("salad"), _("dessert"), _("drink"))),
            F(name=_("Minutes"), type="number"), F(name=_("Portions"), type="number"), F(name=_("Products"), type="memo"),
            F(name=_("How to cook"), type="memo")]),
    ]


class Database(OfficeApp):
    NAME = "base"
    TITLE = N_("Database")
    DOC = Cards
    OPEN = (".dxdb", ".dbf") + formats.TABLES + formats.OFFICE_TABLES
    SAVE = ((".dxdb", "Dornix Office"),)
    FKEYS = [("1", N_("Help"), "help"), ("2", N_("Save"), "save"), ("3", N_("Open"), "open"),
             ("4", N_("Card"), "card"), ("5", N_("Filter"), "filter"), ("6", N_("Sort"), "sort"),
             ("7", N_("Search"), "find"), ("8", N_("Delete"), "delete"), ("9", N_("Report"), "report"),
             ("10", N_("Menu"), "menu")]
    KEYS = {"F4": "card", "F5": "filter", "F6": "sort", "F8": "delete", "F9": "report", "Ins": "add", "C-d": "duplicate",
            "C-g": "goto", "Del": "clear", "S-F5": "filter_by", "C-F2": "next_doc"}
    MENU_ALT = ["f", "e", "r", "d", "v", "w", "h"]

    def __init__(self, office):
        super().__init__(office)
        self.r = self.c = 0         # place in the shown records and fields
        self.top = self.left = 0
        self.card = False           # one record on the screen instead of the list
        self.edit = None
        self.cols = []
        self.zones = []
        self.page = 10

    def new_doc(self):
        """Start with a choice of ready fields."""
        d = self.DOC()
        self._add(d)
        self._place()
        kinds = samples()
        i = self.ui.choose(_("New database"), [n + "   " + ", ".join(f.name for f in fs[:5]) if len(fs) > 1 else n for n, fs in kinds])
        if i:
            d.fields = tuple(kinds[i][1])
            d.title = kinds[i][0]
        return d

    def cmd_new(self):
        self.new_doc()

    def _add(self, d):
        super()._add(d)
        self._place()

    def show_doc(self, doc):
        super().show_doc(doc)
        self._place()

    def _place(self):
        self.r = self.c = self.top = self.left = 0
        self.edit = None

    def cmd_next_doc(self):
        super().cmd_next_doc()
        self._place()

    # ================================================================ menus
    def all_menus(self):
        return [
            self.file_menu((_("&Import a table (CSV, XLSX, ODS, DBF)..."), "", "import"),
                           (_("Expor&t to CSV, XLSX, HTML..."), "", "export")),
            (_("&Edit"), [
                (_("&Undo"), "C-z", "undo"), (_("&Redo"), "C-y", "redo"), None,
                (_("&Copy"), "C-c", "copy"), (_("&Paste"), "C-v", "paste"), (_("Copy the whole r&ecord"), "", "copy_record"), None,
                (_("&Find text..."), "F7", "find"), (_("Find &next"), "S-F7", "find_next"), (_("&Go to record..."), "C-g", "goto")]),
            (_("&Records"), [
                (_("&New record"), "Ins", "add"), (_("&Duplicate"), "C-d", "duplicate"), (_("De&lete"), "F8", "delete"), None,
                (_("&Filter..."), "F5", "filter"), (_("Only with the same &value"), "S-F5", "filter_by"),
                (_("Show &all"), "", "show_all"), (_("&Sort..."), "F6", "sort"), None,
                (_("Remember the filter and the &order..."), "", "keep_query"), (_("&Remembered filters..."), "", "queries"), None,
                (_("Fill the field in all shown re&cords..."), "", "fill")]),
            (_("Fiel&ds"), [
                (_("&New field..."), "", "new_field"), (_("&Change the field..."), "", "edit_field"),
                (_("&Move the field..."), "", "move_field"), (_("&Delete the field"), "", "delete_field"), None,
                (_("&Hide in the list"), "", "hide"), (_("&Show hidden"), "", "unhide"), (_("&Width..."), "", "width"),
                None, (_("&List of fields..."), "", "fields")]),
            (_("Re&ports"), [
                (_("&New report..."), "", "new_report"), (_("&Ready reports..."), "F9", "report"),
                (_("&Totals of the field"), "", "totals")]),
            (_("&View"), [(_("&Card"), "F4", "card"), None] + self.view_items()),
            self.window_menu(), self.help_menu(),
        ]

    MENU_ALT = ["f", "e", "r", "d", "p", "v", "w", "h"]

    def checked(self):
        return {"card": self.card, "filter": bool(self.doc and self.doc.filter), "sort": bool(self.doc and self.doc.sorting)}

    # ================================================================ data
    @property
    def rows(self):
        return self.doc.shown()

    @property
    def number(self):
        """The current record, or None in an empty list."""
        rows = self.rows
        if not rows:
            return None
        self.r = max(0, min(self.r, len(rows) - 1))
        return rows[self.r]

    def _visible(self):
        """Fields of the list."""
        return [i for i, f in enumerate(self.doc.fields) if not f.hidden] or [0]

    def _width(self, i):
        f = self.doc.fields[i]
        if f.width:
            return f.width
        some = self.rows[self.top:self.top + 60]
        w = max([display_width(f.name)] + [display_width(self.doc.text(n, i).split("\n")[0]) for n in some])
        return max(4, min(w, 34)) + 2

    def as_text(self):
        rows = self.doc.table(all_fields=False)
        cols = [i for i, f in enumerate(self.doc.fields) if not f.hidden]
        return framed(rows, [self.doc.fields[i].numeric for i in cols])

    # ================================================================ drawing
    def draw_body(self, y, h, W):
        self.c = max(0, min(self.c, len(self.doc.fields) - 1))
        self.zones = []
        return self._draw_card(y, h, W) if self.card else self._draw_list(y, h, W)

    def _draw_list(self, y, h, W):
        d, p, ui = self.doc, self.pal, self.ui
        rows = self.rows
        cur = self.number
        self.page = n = h - 1
        self.top = max(self.r - n + 1, min(self.top, self.r))
        self.top = max(0, min(self.top, len(rows) - n))
        vis = self._visible()
        if self.c not in vis:
            self.c = min(vis, key=lambda i: abs(i - self.c))
        at = vis.index(self.c)
        self.left = max(0, min(self.left, at))
        gutter = max(3, len(str(len(rows)))) + 1
        widths = {i: self._width(i) for i in vis}
        while self.left < at and gutter + sum(widths[i] for i in vis[self.left:at + 1]) > W:
            self.left += 1
        self.cols, x = [], gutter
        for i in vis[self.left:]:
            if x >= W:
                break
            self.cols.append((i, x, min(widths[i], W - x)))
            x += widths[i]
        ui.fill(y, 0, W, p["tabs"])
        order = dict(d.sorting)
        filtered = {t[0] for t in d.filter}
        for i, x, w in self.cols:
            f = d.fields[i]
            mark = (" ▼" if order[f.name] else " ▲") if f.name in order else ""
            mark += " *" if f.name in filtered else ""
            name = clip(f.name, max(1, w - 2 - len(mark)))[0] + mark
            inner = w - 1 if x + w < W else w       # the last place is for the line between columns
            ui.put(y, x, pad(" " + name, inner), p["tab_active"] if i == self.c else p["tabs"])
            if inner < w:
                ui.put(y, x + inner, "│", p["tabs"])
        cursor = None
        for k in range(n):
            yy = y + 1 + k
            if self.top + k >= len(rows):
                ui.fill(yy, 0, W, p["text"])
                continue
            num = rows[self.top + k]
            on = num == cur
            base = p["curline"] if on else p["text"]
            ui.fill(yy, 0, W, base)
            ui.put(yy, 0, str(self.top + k + 1).rjust(gutter - 1), p["linenum_cur"] if on else p["linenum"])
            for i, x, w in self.cols:
                f = d.fields[i]
                here = on and i == self.c
                inner = w - 1 if x + w < W else w
                if inner < w:
                    ui.put(yy, x + inner, "│", p["special_cur"] if on else p["eof"])
                if here and self.edit:
                    cursor = self.edit.draw(ui, yy, x, inner, p["input_focus"], True)
                    continue
                v = d.value(num, i)
                text = f.show(v).replace("\n", " ¶ ")
                if f.type == "bool":
                    text = "✓" if v else "·"
                a = p["list_sel"] if here else base
                if here:
                    ui.fill(yy, x, inner, a)
                right = type(v) in (int, float)
                ui.put(yy, x, (pad(text, w - 1, "r") if right else " " + clip(text, w - 2)[0]), a, inner)
            self.zones.append((yy, self.top + k, None))
        if not rows:
            text = _("No records yet. Ins - a new record, F10 - menu: fields, import.") if not d.records else \
                _("No record fits the filter. F5 - change it.")
            for k, ln in enumerate(_wrap(text, W - 8)):
                ui.put(y + 2 + k, 4, ln, p["special"])
        return cursor

    def _card_rows(self, W):
        """[(field, line of its value, text, is it the first line)]"""
        d = self.doc
        num = self.number
        out = []
        self.lab = min(max(display_width(f.name) for f in d.fields) + 3, W // 3)
        w = min(80, W - self.lab - 6)
        for i, f in enumerate(d.fields):
            text = d.text(num, i) if num is not None else ""
            if f.type == "bool":
                text = _("yes") if num is not None and d.value(num, i) else _("no")
            lines = [ln for t in text.split("\n") for ln in (_wrap(t, w - 2) or [""])]
            out += [(i, k, ln) for k, ln in enumerate(lines)]
        return out, w

    def _draw_card(self, y, h, W):
        d, p, ui = self.doc, self.pal, self.ui
        for k in range(h):
            ui.fill(y + k, 0, W, p["text"])
        num = self.number
        if num is None:
            return self._draw_list(y, h, W)
        rows, w = self._card_rows(W)
        ui.fill(y, 0, W, p["tabs"])
        ui.put(y, 2, _("Record %d of %d") % (self.r + 1, len(self.rows)), p["tab_active"])
        ui.put(y, W - 26 if W > 70 else W, "PgUp ◄  ► PgDn", p["tabs"])
        at = next(k for k, r in enumerate(rows) if r[0] == self.c)
        end = max(k for k, r in enumerate(rows) if r[0] == self.c)
        gap = 2 if len(rows) * 2 < h - 2 and all(r[1] == 0 for r in rows) else 1
        n = (h - 2) // gap
        top = max(0, min(max(0, end - n + 1), at))
        cursor = None
        for k in range(n):
            if top + k >= len(rows):
                break
            i, line, text = rows[top + k]
            f = d.fields[i]
            yy = y + 2 + k * gap
            on = i == self.c
            if line == 0:
                ui.put(yy, 2, pad(f.name, self.lab - 1), p["linenum_cur"] if on else p["special"])
            if on and self.edit and line == 0:
                cursor = self.edit.draw(ui, yy, self.lab + 2, w, p["input_focus"], True)
                continue
            a = p["list_sel"] if on else p["curline"] if f.type != "formula" else p["text"]
            ui.fill(yy, self.lab + 2, w, a)
            ui.put(yy, self.lab + 3, text, a, w - 1)
            self.zones.append((yy, self.r, i))
        return cursor

    def status_parts(self):
        d = self.doc
        out = []
        if d.filter:
            out.append((_(" FILTER "), "status_acc"))
        out.append((" %d/%d " % (self.r + 1 if self.rows else 0, len(self.rows)), "status_hi"))
        return out

    def status_left(self):
        if self.edit:
            return _("Enter - ready   Esc - leave it")
        f = self.doc.fields[self.c]
        about = f.name + ": " + type_names()[f.type]
        if f.type == "formula":
            about += "  = " + self.doc.show_formula(f)
        return super().status_left() + "   " + about

    # ================================================================ typing
    def start_edit(self, text=None):
        num = self.number
        if num is None:
            self.cmd_add()
            num = self.number
        f = self.doc.fields[self.c]
        v = self.doc.value(num, self.c)
        if f.type == "formula":
            return self.message(_("This field is calculated: Fields - Change the field"))
        if f.type == "memo":
            r = self.ui.form(f.name, [{"type": "text", "name": "v", "label": _("&Text:"), "value": (v or "") + (text or ""), "rows": 12}],
                             76, focus=0)
            if r is not None:
                self._store_value(r["v"].rstrip() or None)
            return
        if f.type == "bool":
            if text in (None, " "):
                self._store_value(not v)
            elif text:
                self._store_value(yes(text))
            return
        if f.type == "choice" and text is None:
            return self._choose_value(f, v)
        if f.type == "date" and text is None:
            day = self.ui.pick_date(v, self.office.opt["first_weekday"])
            if day:
                self._store_value(day)
            return
        history = sorted({str(self.doc.records[n][self.c]) for n in self.doc.records if self.doc.records[n][self.c]})[:500] \
            if f.type == "text" and len(self.doc.records) < 5000 else None
        self.edit = LineEdit(f.edit_text(v) if text is None else text, history)
        self.edit.fresh = False

    def _choose_value(self, f, v):
        items = list(f.choices)
        extra = _("Another...")
        i = self.ui.choose(f.name, [_("(empty)")] + items + [extra], items.index(v) + 1 if v in items else 0, filterable=True)
        if i is None:
            return
        if i == len(items) + 1:
            t = self.ui.prompt(f.name, _("&New value:"), "")
            if not t:
                return
            self._store_choice(t.strip())
        else:
            self._store_value(items[i - 1] if i else None)

    def _store_choice(self, t):
        d, i = self.doc, self.c
        f = d.fields[i]
        with d.edit():
            if t and t not in f.choices:
                same = next((c for c in f.choices if c.lower() == t.lower()), None)
                if same:
                    t = same
                else:
                    d.set_field(i, f.copy(choices=f.choices + (t,)))
            d.set(self.number, i, t or None)

    def _store_value(self, v):
        n = self.number
        with self.doc.edit():
            self.doc.set(n, self.c, v)
        self._stay(n)

    def _stay(self, n):
        """After a change the order may be another one: go where the record is now."""
        rows = self.rows
        if n in rows:
            self.r = rows.index(n)
        else:
            self.message(_("The record does not fit the filter any more"))

    def finish(self):
        f = self.doc.fields[self.c]
        t = self.edit.text
        if f.type == "choice":
            t = t.strip()
            fit = [c for c in f.choices if c.lower().startswith(t.lower())] if t else []
            self.edit = None
            self._store_choice(fit[0] if fit else t)
            return True
        try:
            v = f.read(t)
        except ValueError as e:
            self.message(str(e), error=True)
            return False
        self.edit = None
        self._store_value(v)
        return True

    # ================================================================ keys
    def on_key(self, k):
        vis = self._visible() if not self.card else list(range(len(self.doc.fields)))
        if self.edit:
            if k == "Esc":
                self.edit = None
            elif k in ("Enter", "Tab", "S-Tab"):
                if self.finish():
                    self._after(k, vis)
            elif k == "F4" and self.doc.fields[self.c].type == "date":
                self.edit = None
                self.start_edit()
            elif k in ("F2", "C-s", "F10", "F6", "M-q", "F11", "C-F6", "M-x", "C-q", "PgDn", "PgUp"):
                if self.finish():
                    self.handle(k)
            elif k in ("Down", "Up") and not self.edit.history:
                if self.finish():
                    self.on_key(k)
            else:
                self.edit.handle(k if not isinstance(k, tuple) else ("Paste", " ".join(k[1].split("\n"))))
            return True
        if isinstance(k, tuple):
            self._paste(k[1])
            return True
        at = vis.index(self.c) if self.c in vis else 0
        last = max(0, len(self.rows) - 1)
        if k in ("Up", "Down") and self.card:
            self.c = vis[max(0, min(at + (1 if k == "Down" else -1), len(vis) - 1))]
        elif k in ("Up", "Down"):
            if k == "Down" and self.r >= last and self.rows and self._filled(self.number):
                self.cmd_add()
            else:
                self.r = max(0, min(self.r + (1 if k == "Down" else -1), last))
        elif k in ("PgUp", "PgDn"):
            step = 1 if self.card else self.page
            if self.card and k == "PgDn" and self.r >= last and self.rows and self._filled(self.number):
                self.cmd_add()
            else:
                self.r = max(0, min(self.r + (step if k == "PgDn" else -step), last))
        elif k in ("Left", "Right"):
            self.c = vis[max(0, min(at + (1 if k == "Right" else -1), len(vis) - 1))]
        elif k == "Home":
            self.c = vis[0]
        elif k == "End":
            self.c = vis[-1]
        elif k in ("C-Home", "C-End"):
            self.r = 0 if k == "C-Home" else last
        elif k in ("Tab", "S-Tab"):
            self._after(k, vis)
        elif k == "Enter":
            self.start_edit()
        elif k == "Esc":
            if self.card:
                self.card = False
        elif k == "Backspace":
            self.execute("clear")
        elif isinstance(k, str) and len(k) == 1 and k.isprintable():
            self.start_edit(k)
        else:
            return False
        return True

    def _filled(self, n):
        return any(v not in (None, "", False) for v in self.doc.records[n])

    def _after(self, k, vis):
        """Enter goes down in the card and to the right in the list; after the last field a new record begins."""
        i = vis.index(self.c) + (-1 if k == "S-Tab" else 1)
        if 0 <= i < len(vis):
            self.c = vis[i]
        elif i >= len(vis):
            self.c = vis[0]
            if self.r < len(self.rows) - 1:
                self.r += 1
            elif self.number is not None and self._filled(self.number):
                self.cmd_add()

    def on_click(self, y, x, bs):
        if not bs & CLICK:
            return
        if self.edit and not self.finish():
            return
        for yy, r, i in self.zones:
            if yy == y:
                old = self.r, self.c
                self.r = r
                self.c = i if i is not None else next((c for c, cx, w in self.cols if cx <= x < cx + w), self.c)
                if (self.r, self.c) == old:
                    self.start_edit()
                return
        if not self.card and y == self.y0:
            for i, cx, w in self.cols:
                if cx <= x < cx + w:
                    self.c = i
                    name = self.doc.fields[i].name
                    down = self.doc.sorting[:1] == ((name, False),)
                    with self.doc.edit():
                        self.doc.assign(self.doc, "sorting", ((name, down),))

    def on_wheel(self, step, y, x):
        for _i in range(3 if not self.card else 1):
            self.r = max(0, min(self.r + step, len(self.rows) - 1))

    # ================================================================ records
    def cmd_card(self):
        self.card = not self.card

    def cmd_add(self):
        with self.doc.edit():
            n = self.doc.add()
        rows = self.rows
        if n not in rows:
            self.message(_("The new record does not fit the filter, all records are shown"))
            self.cmd_show_all()
            rows = self.rows
        self.r = rows.index(n)
        self.c = self._visible()[0]

    def cmd_duplicate(self):
        n = self.number
        if n is not None:
            with self.doc.edit():
                m = self.doc.add(self.doc.records[n])
            self._stay(m)

    def cmd_delete(self):
        n = self.number
        if n is not None:
            with self.doc.edit():
                self.doc.delete([n])
            self.message(_("The record was deleted   Ctrl+Z - undo"))

    def cmd_clear(self):
        if self.number is not None and self.doc.fields[self.c].type != "formula":
            self._store_value(None)

    def cmd_copy(self):
        if self.number is not None:
            t = self.doc.text(self.number, self.c)
            self.set_clip(t)
            self.message(_("Copied: %s") % t[:40])

    def cmd_cut(self):
        self.cmd_copy()
        self.cmd_clear()

    def cmd_copy_record(self):
        n = self.number
        if n is not None:
            self.set_clip("\n".join("%s: %s" % (f.name, self.doc.text(n, i)) for i, f in enumerate(self.doc.fields) if self.doc.text(n, i)))
            self.message(_("Copied"))

    def cmd_paste(self):
        text = self.get_clip()[0]
        if text:
            self._paste(text)

    def _paste(self, text):
        """A value, or lines of a table: every line becomes a record."""
        d = self.doc
        text = text.rstrip("\n")
        if "\t" not in text and ("\n" not in text or d.fields[self.c].type == "memo"):
            try:
                v = d.fields[self.c].read(text)
            except ValueError as e:
                return self.message(str(e), error=True)
            if self.number is None:
                self.cmd_add()
            return self._store_value(v)
        lines = [ln.split("\t") for ln in text.split("\n")]
        cols = [i for i in range(self.c, len(d.fields)) if d.fields[i].type != "formula"]
        bad = 0
        with d.edit():
            for ln in lines:
                rec = list(d.blank())
                for i, t in zip(cols, ln):
                    try:
                        rec[i] = d.fields[i].read(t)
                    except ValueError:
                        bad += 1
                d.add(rec)
        self.message(_("Records added: %d") % len(lines) + ("  " + _("values that did not fit: %d") % bad if bad else ""), error=bad > 0)

    def cmd_goto(self):
        n = self._ask_int(_("Go to"), _("&Record number:"), self.r + 1, 1, max(1, len(self.rows)))
        if n:
            self.r = n - 1

    def cmd_find(self):
        q = self.ui.prompt(_("Search"), _("&Find:"), self.last_find, history=self.state.get_history("find"))
        if q:
            self.last_find = q
            self.state.add_history("find", q, private=self.doc.lock is not None)
            self._find(0)

    def cmd_find_next(self):
        self._find(1) if self.last_find else self.cmd_find()

    def _find(self, skip):
        rows, low = self.rows, self.last_find.lower()
        n = len(self.doc.fields)
        places = [(r, i) for r in range(len(rows)) for i in range(n)]
        if not places:
            return self.message(_("Not found: %s") % self.last_find, error=True)
        start = self.r * n + self.c + skip
        for k in range(len(places)):
            r, i = places[(start + k) % len(places)]
            if low in self.doc.text(rows[r], i).lower():
                self.r, self.c = r, i
                if self.doc.fields[i].hidden:
                    self.card = True
                return
        self.message(_("Not found: %s") % self.last_find, error=True)

    # ================================================================ filter and order
    def _names(self):
        return [(f.name, f.name) for f in self.doc.fields]

    def cmd_filter(self):
        d = self.doc
        ops = [(o, op_names()[o]) for o in OPS]
        none = [("", _("(no condition)"))]
        have = list(d.filter[:4]) or [(d.fields[self.c].name, "has", "")]
        fields = []
        for k in range(4):
            name, op, text = have[k] if k < len(have) else ("", "has", "")
            fields += [{"type": "choice", "name": "f%d" % k, "label": _("Field:"), "value": name, "items": none + self._names()},
                       {"type": "choice", "name": "o%d" % k, "label": _("  condition:"), "value": op, "items": ops},
                       {"type": "edit", "name": "v%d" % k, "label": _("  value:"), "value": text}]
        fields.append({"type": "choice", "name": "any", "label": _("Records that fit:"), "value": d.any,
                       "items": [(False, _("all conditions")), (True, _("at least one"))]})
        v = self.ui.form(_("Filter"), fields, 64, focus=2)
        if v is None:
            return
        tests = tuple((v["f%d" % k], v["o%d" % k], v["v%d" % k].strip()) for k in range(4)
                      if v["f%d" % k] and (v["v%d" % k].strip() or v["o%d" % k] in ("empty", "full", "=", "<>")))
        with d.edit():
            d.assign(d, "filter", tests)
            d.assign(d, "any", v["any"])
        self.r = 0
        self.message(_("Found: %d of %d") % (len(self.rows), len(d.records)))

    def cmd_filter_by(self):
        n = self.number
        if n is None:
            return
        d, f = self.doc, self.doc.fields[self.c]
        v = d.value(n, self.c)
        test = (f.name, "=" if v is not None else "empty", f.edit_text(v) if not isinstance(v, bool) else _("yes") if v else "0")
        with d.edit():
            d.assign(d, "filter", tuple(t for t in d.filter if t[0] != f.name) + (test,))
            d.assign(d, "any", False)
        self._stay(n)

    def cmd_show_all(self):
        d, n = self.doc, self.number
        with d.edit():
            d.assign(d, "filter", ())
        if n is not None:
            self._stay(n)

    def cmd_sort(self):
        d = self.doc
        none = [("", _("(no)"))]
        have = list(d.sorting[:3]) or [(d.fields[self.c].name, False)]
        fields = []
        for k in range(3):
            name, down = have[k] if k < len(have) else ("", False)
            fields += [{"type": "choice", "name": "f%d" % k, "label": _("Sort by:") if k == 0 else _("then by:"), "value": name,
                        "items": none + self._names()},
                       {"type": "check", "name": "d%d" % k, "label": _("from the largest to the smallest"), "value": down}]
        v = self.ui.form(_("Sort"), fields, 60, check=lambda v: None)
        if v is None:
            return
        n = self.number
        with d.edit():
            d.assign(d, "sorting", tuple((v["f%d" % k], v["d%d" % k]) for k in range(3) if v["f%d" % k]))
        if n is not None:
            self._stay(n)

    def cmd_keep_query(self):
        d = self.doc
        if not d.filter and not d.sorting:
            return self.message(_("There is neither a filter nor an order to remember"))
        name = self.ui.prompt(_("Remember"), _("&Name:"), "")
        if name and name.strip():
            with d.edit():
                d.put(d.queries, name.strip(), (d.filter, d.any, d.sorting))
            self.message(_("Remembered: %s") % name.strip())

    def cmd_queries(self):
        d = self.doc
        while True:
            names = sorted(d.queries, key=str.lower)
            if not names:
                return self.message(_("Nothing is remembered yet"))
            i = self.ui.choose(_("Remembered filters"), names, delete=True, hint=_("Enter - use   Del - delete"))
            if i is None:
                return
            if isinstance(i, tuple):
                from .history import GONE
                with d.edit():
                    d.put(d.queries, names[i[1]], GONE)
                continue
            f, some, order = d.queries[names[i]]
            with d.edit():
                d.assign(d, "filter", f)
                d.assign(d, "any", some)
                d.assign(d, "sorting", order)
            self.r = 0
            return

    def cmd_fill(self):
        d, f = self.doc, self.doc.fields[self.c]
        if f.type == "formula" or not self.rows:
            return
        t = self.ui.prompt(_("Fill"), _("&New value:"), "", text=_("Field \"%s\", records: %d") % (f.name, len(self.rows)))
        if t is None:
            return
        try:
            v = f.read(t)
        except ValueError as e:
            return self.message(str(e), error=True)
        with d.edit():
            for n in list(self.rows):
                d.set(n, self.c, v)

    # ================================================================ fields
    def _field_form(self, title, f, i=None):
        d = self.doc

        def check(v):
            name = clean_name(v["name"])
            if not name:
                return _("The field needs a name")
            if any(k != i and g.name.lower() == name.lower() for k, g in enumerate(d.fields)):
                return _("There is a field with this name already")
            if v["type"] == "formula":
                try:
                    if not v["formula"].strip():
                        return _("Write the formula: [Price]*[Count]")
                    d.read_formula(v["formula"])
                except FormulaError as e:
                    return _("There is a mistake in the formula: %s") % e
            if v["digits"].strip() and not (v["digits"].strip().isdigit() and int(v["digits"]) <= 10):
                return _("Not a suitable number")
            return None
        v = self.ui.form(title, [
            {"type": "edit", "name": "name", "label": _("&Name:"), "value": f.name},
            {"type": "choice", "name": "type", "label": _("&Kind:"), "value": f.type, "items": [(t, type_names()[t]) for t in TYPES]},
            {"type": "edit", "name": "choices", "label": _("&List, with commas:"), "value": ", ".join(f.choices)},
            {"type": "edit", "name": "formula", "label": _("&Formula:"), "value": d.show_formula(f) if f.formula else ""},
            {"type": "edit", "name": "digits", "label": _("&Decimals:"), "value": "" if f.digits is None else str(f.digits)},
            {"type": "edit", "name": "default", "label": _("&Usual value:"), "value": f.default},
        ], 68, check=check, text=_("The list is for the kind \"one of a list\"; a formula has names of fields in brackets: [Price]*[Count]. "
                                   "The usual value is put into new records; = is today."))
        if v is None:
            return None
        return f.copy(name=clean_name(v["name"]), type=v["type"],
                      choices=tuple(dict.fromkeys(c.strip() for c in v["choices"].split(",") if c.strip())),
                      formula=d.read_formula(v["formula"]) if v["type"] == "formula" else "",
                      digits=int(v["digits"]) if v["digits"].strip() else None, default=v["default"].strip())

    def cmd_new_field(self):
        f = self._field_form(_("New field"), Field())
        if f:
            with self.doc.edit():
                self.doc.add_field(self.c + 1, f)
            self.c += 1

    def cmd_edit_field(self):
        d, i = self.doc, self.c
        new = self._field_form(_("Field"), d.fields[i], i)
        if new is None:
            return
        lost = d.misfits(i, new) if new.type != d.fields[i].type else 0
        if lost and not self.ui.confirm(_("Field"), _("%d value(s) do not fit the new kind and will be lost. Continue?") % lost,
                                        default=1, cancel=False):
            return
        with d.edit():
            d.set_field(i, new)

    def cmd_delete_field(self):
        d, i = self.doc, self.c
        if len(d.fields) == 1:
            return self.message(_("The last field cannot be deleted"), error=True)
        f = d.fields[i]
        users = [g.name for g in d.fields if "[%s]" % f.name in g.formula]
        full = sum(1 for r in d.records.values() if r[i] not in (None, ""))
        text = _("Delete the field \"%s\" with %d value(s)?") % (f.name, full)
        if users:
            text += "\n" + _("It is used by the formulas: %s") % ", ".join(users)
        if (full or users) and not self.ui.confirm(_("Field"), text, default=1, cancel=False):
            return
        with d.edit():
            d.delete_field(i)

    def cmd_move_field(self):
        d = self.doc
        names = [f.name for f in d.fields]
        rest = names[:self.c] + names[self.c + 1:]
        j = self.ui.choose(_("Move \"%s\"") % names[self.c], [_("To the beginning")] + [_("After \"%s\"") % n for n in rest])
        if j is not None:
            with d.edit():
                d.move_field(self.c, j)
            self.c = j

    def _set(self, **kw):
        d = self.doc
        with d.edit():
            d.assign(d, "fields", d.fields[:self.c] + (d.fields[self.c].copy(**kw),) + d.fields[self.c + 1:])

    def cmd_hide(self):
        if len(self._visible()) > 1:
            self._set(hidden=True)
            self.message(_("The field is hidden in the list, the card shows it (F4)"))

    def cmd_unhide(self):
        d = self.doc
        with d.edit():
            d.assign(d, "fields", tuple(f.copy(hidden=False) for f in d.fields))

    def cmd_width(self):
        w = self._ask_int(_("Width"), _("&Width (0 - by the content):"), self.doc.fields[self.c].width, 0, 120)
        if w is not None:
            self._set(width=w)

    def cmd_fields(self):
        d = self.doc
        names = type_names()
        i = self.ui.columns(_("Fields"), [(f.name, names[f.type], d.show_formula(f) if f.formula else ", ".join(f.choices)) for f in d.fields],
                            (_("Name"), _("Kind"), _("List or formula")), self.c)
        if i is not None:
            self.c = i
            self.card = self.card or d.fields[i].hidden

    # ================================================================ reports
    def cmd_totals(self):
        d, i = self.doc, self.c
        f = d.fields[i]
        from .cards import _calc
        vals = [d.value(n, i) for n in self.rows]
        lines = ["%s: %s" % (name, _calc(k, vals, f)) for k, name in total_names() if k and _calc(k, vals, f)]
        self.ui.message(f.name, "\n".join(lines) or _("There is nothing to count"))

    def _report_form(self, title, about):
        d = self.doc
        fields = [{"type": "edit", "name": "title", "label": _("&Title:"), "value": about["title"]},
                  {"type": "choice", "name": "group", "label": _("&Group by:"), "value": about.get("group", ""),
                   "items": [("", _("(no)"))] + self._names()},
                  {"type": "check", "name": "details", "label": _("&Records too, not only totals"), "value": about.get("details", True)},
                  {"type": "label", "label": _("Fields of the report and their totals:"), "head": True}]
        for k, f in enumerate(d.fields):
            fields.append({"type": "choice", "name": "t%d" % k, "label": clip(f.name, 26)[0] + ":",
                           "value": about.get("totals", {}).get(f.name, "") if f.name in about["fields"] else "-",
                           "items": [("-", _("not in the report")), ("", _("without a total"))] + total_names()[1:]})
        v = self.ui.form(title, fields, 66, check=lambda v: None if v["title"].strip() else _("The report needs a name"))
        if v is None:
            return None
        names = [f.name for k, f in enumerate(d.fields) if v["t%d" % k] != "-"]
        if not names:
            return None
        return {"title": v["title"].strip(), "group": v["group"], "details": v["details"], "fields": names,
                "totals": {f.name: v["t%d" % k] for k, f in enumerate(d.fields) if v["t%d" % k] not in ("-", "")}}

    def cmd_new_report(self):
        d = self.doc
        about = {"title": _("Report %d") % (len(d.reports) + 1), "fields": [f.name for f in d.fields if not f.hidden and f.type != "memo"],
                 "totals": {f.name: "sum" for f in d.fields if f.type in ("money", "formula")}}
        about = self._report_form(_("New report"), about)
        if about:
            with d.edit():
                d.put(d.reports, about["title"], about)
            self.show_report(about["title"])

    def cmd_report(self):
        d = self.doc
        if not d.reports:
            return self.cmd_new_report()
        names = sorted(d.reports, key=str.lower)
        i = self.ui.choose(_("Reports"), names + [_("New report...")], delete=True, hint=_("Enter - show   Del - delete"))
        if i is None:
            return
        if isinstance(i, tuple):
            if i[1] < len(names):
                from .history import GONE
                with d.edit():
                    d.put(d.reports, names[i[1]], GONE)
                self.message(_("Deleted: %s   Ctrl+Z - undo") % names[i[1]])
            return
        if i == len(names):
            return self.cmd_new_report()
        self.show_report(names[i])

    def report_text(self, name):
        """The report as text for the screen and the printer."""
        d = self.doc
        lines = d.report(d.reports[name])
        cols = [c for c in (d.index(n) for n in d.reports[name]["fields"]) if c is not None]
        n = len(cols)
        rows = [t for k, t in lines if k in ("head", "row", "total")]
        w = [min(40, max(display_width(r[i].replace("\n", " ")) for r in rows)) for i in range(n)]
        right = [d.fields[c].numeric for c in cols]

        def line(cells):
            return "  ".join(pad(c.replace("\n", " "), w[i], "r" if right[i] else "l") for i, c in enumerate(cells)).rstrip()
        rule = "─" * (sum(w) + 2 * (n - 1))
        out = []
        for kind, cells in lines:
            if kind == "title":
                out += ["## " + cells[0], ""]
            elif kind == "head":
                out += [line(cells), rule]
            elif kind == "group":
                out.append("## " + cells[0])
            elif kind == "total":
                out += [rule, line(cells)] if d.reports[name].get("details", True) or cells is lines[-1][1] else [line(cells)]
            elif kind == "gap":
                out.append("")
            else:
                out.append(line(cells))
        return "\n".join(out)

    def show_report(self, name):
        text = self.report_text(name)
        self.ui.view_text(name, text)
        plain = text.replace("## ", "")
        r = self.ui.choose(name, [_("Close"), _("Into the text editor"), _("Print..."), _("To a file: HTML, CSV..."), _("Change the report...")])
        if r == 1:
            self.office.new_text(self, name, plain)
        elif r == 2:
            self.print_text(plain)
        elif r == 3:
            rows = [t for k, t in self.doc.report(self.doc.reports[name]) if t and k != "title"]

            def make(ext):
                if ext == ".html":
                    from .markup import html_table
                    return html_table(name, rows).encode("utf-8")
                return _csv(rows)
            self.export(name, ((".html", "HTML"), (".csv", "CSV")), make)
        elif r == 4:
            d = self.doc
            about = self._report_form(name, d.reports[name])
            if about:
                from .history import GONE
                with d.edit():
                    d.put(d.reports, name, GONE)
                    d.put(d.reports, about["title"], about)
                self.show_report(about["title"])

    # ================================================================ files
    def cmd_import(self):
        path = self.ui.file_dialog(_("Import a table"), self._folder())
        if not path:
            return
        d = Cards(path)
        try:
            with open(path, "rb") as f:
                d.load(f.read(), ext_of(path))
        except Exception as e:
            return self.ui.message(_("Error"), _("Cannot open file:\n%s\n%s") % (path, e or type(e).__name__), error=True)
        d.path = None
        cur = self.doc
        same = [cur.index(f.name) for f in d.fields]
        if cur.records and any(i is not None for i in same) and self.ui.confirm(
                _("Import"), _("Add the records to this database?\nFields with the same names: %s") %
                ", ".join(f.name for f, i in zip(d.fields, same) if i is not None),
                ((_("&Add here"), True), (_("&New database"), False)), cancel=None):
            bad = 0
            with cur.edit():
                for rec in d.records.values():
                    new = list(cur.blank())
                    for f, i, v in zip(d.fields, same, rec):
                        if i is not None and v is not None and cur.fields[i].type != "formula":
                            try:
                                new[i] = v if f.type == cur.fields[i].type else cur.fields[i].read(f.edit_text(v))
                            except ValueError:
                                bad += 1
                    cur.add(new)
            return self.message(_("Records added: %d") % len(d.records) + ("  " + _("values that did not fit: %d") % bad if bad else ""),
                                error=bad > 0)
        d.title = os.path.splitext(os.path.basename(path))[0]
        self._add(d)
        self.message(_("Records: %d. Check the kinds of the fields: menu Fields") % len(d.records))

    def cmd_export(self):
        d = self.doc

        def make(ext):
            if ext == ".csv":
                return _csv(d.table())
            if ext == ".html":
                from .markup import html_table
                return html_table(d.name, d.table()).encode("utf-8")
            return d.workbook().dump(ext)
        self.export(_("Export"), ((".xlsx", "Excel"), (".csv", "CSV"), (".ods", "LibreOffice"), (".html", "HTML")), make)


def _csv(rows):
    out = io.StringIO()
    csv.writer(out, delimiter=";" if numfmt.decimal_mark() == "," else ",").writerows(rows)
    return ("\ufeff" + out.getvalue()).encode("utf-8", "replace")


__all__ = ["Database", "Cards", "Field", "FormatError", "datetime"]
