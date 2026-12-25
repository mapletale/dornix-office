"""Contacts: the address book."""

import datetime
import re
import secrets
import time

from ded.i18n import N_, _
from ded.textutil import display_width
from ded.ui import _wrap, clip, hot_match

from .agenda import Item, parse_when
from .base import FileDoc, FormatError
from .dates import fmt_date, parse_date
from .history import GONE
from .personal import PersonalApp, peek
from .sheet import framed
from .vobject import Line, components, decode, escape, fold, split, unescape, unfold, write
from .widgets import CLICK, add_months, pad

_KNOWN = {"VERSION", "PRODID", "FN", "N", "ORG", "TITLE", "TEL", "EMAIL", "ADR", "URL", "BDAY", "NOTE",
          "CATEGORIES", "UID", "REV"}


class Person:
    """A record. Never changed in place: see copy()."""

    FIELDS = {"uid": "", "last": "", "first": "", "middle": "", "prefix": "", "suffix": "", "name": "", "org": "",
              "job": "", "phones": (), "emails": (), "address": ("", "", "", "", ""), "more_addresses": (),
              "url": "", "birthday": None, "no_year": False, "group": "", "notes": "", "extra": ()}
    __slots__ = tuple(FIELDS)

    def __init__(self, **kw):
        for k, v in self.FIELDS.items():
            setattr(self, k, kw.get(k, v))
        if not self.uid:
            self.uid = secrets.token_hex(12)

    def copy(self, **kw):
        return Person(**dict({k: getattr(self, k) for k in self.FIELDS}, **kw))

    @property
    def shown(self):
        """How the record is called in the list."""
        parts = [self.last, self.first, self.middle]
        return " ".join(p for p in parts if p) or self.name or self.org or \
            (self.emails[0][1] if self.emails else self.phones[0][1] if self.phones else _("Without a name"))

    @property
    def full(self):
        """How the person is addressed on an envelope."""
        return self.name or " ".join(p for p in (self.prefix, self.first, self.middle, self.last) if p) or self.org

    @property
    def address_lines(self):
        street, city, region, code, country = self.address
        line = " ".join(p for p in (code, city) if p)
        if region and region != city:
            line = ", ".join(p for p in (line, region) if p)
        return [p for p in street.split("\n") + [line, country] if p]

    def search(self):
        out = [self.shown, self.full, self.org, self.job, self.group, self.notes, " ".join(self.address_lines)]
        out += [v for _k, v in self.phones + self.emails]
        out += [re.sub(r"\D", "", v) for _k, v in self.phones]
        return "\n".join(out).lower()

    def fields(self):
        """The record as {name of a field: text}: for letters, tables and CSV."""
        street, city, region, code, country = self.address

        def nth(values, i):
            return values[i][1] if i < len(values) else ""
        return {_("Name"): self.full, _("First name"): self.first, _("Middle name"): self.middle,
                _("Last name"): self.last, _("Organization"): self.org, _("Position"): self.job,
                _("Phone"): nth(self.phones, 0), _("Phone 2"): nth(self.phones, 1), _("Email"): nth(self.emails, 0),
                _("Email 2"): nth(self.emails, 1), _("Street"): street.replace("\n", ", "), _("City"): city,
                _("Region"): region, _("Postal code"): code, _("Country"): country, _("Website"): self.url,
                _("Birthday"): self.birthday_text(), _("Group"): self.group, _("Notes"): self.notes}

    def birthday_text(self):
        if self.birthday is None:
            return ""
        text = fmt_date(self.birthday)
        return re.sub(r"[./]?0*%d$" % self.birthday.year, "", text) if self.no_year else text


# ================================================================ vCard
def read(data):
    people, extra = [], []
    top = components(unfold(decode(data)))
    if data.strip() and not any(isinstance(c, tuple) and c[0] == "VCARD" for c in top):
        raise FormatError("BEGIN:VCARD?")
    for c in top:
        if isinstance(c, tuple) and c[0] == "VCARD":
            people.append(_read_person(c[1]))
        else:
            extra.append(c)
    return people, extra


def _kind(ln):
    kinds = [k.lower() for k in ln.params.get("TYPE", ())]
    for k in ("cell", "work", "home", "fax", "pager", "main"):
        if k in kinds:
            return k
    return ""


def _read_person(content):
    p = Person(uid="-")
    p.uid = ""
    phones, emails, addresses, extra = [], [], [], []
    for ln in content:
        if isinstance(ln, tuple) or ln.name not in _KNOWN:
            extra.append(ln)
            continue
        n, v = ln.name, ln.value
        if n == "N":
            p.last, p.first, p.middle, p.prefix, p.suffix = (
                [x.replace("\n", " ").strip() for x in split(v, ";")] + [""] * 5)[:5]
        elif n == "FN":
            p.name = unescape(v).strip()
        elif n == "ORG":
            p.org = ", ".join(x for x in split(v, ";") if x)
        elif n == "TITLE":
            p.job = unescape(v)
        elif n == "TEL":
            phones.append((_kind(ln), re.sub(r"^tel:", "", unescape(v))))
        elif n == "EMAIL":
            emails.append((_kind(ln), unescape(v)))
        elif n == "ADR":
            box, more, street, city, region, code, country = (split(v, ";") + [""] * 7)[:7]
            addresses.append((_kind(ln), ("\n".join(x for x in (box, street, more) if x), city, region, code, country)))
        elif n == "URL":
            p.url = p.url or unescape(v)
        elif n == "BDAY":
            m = re.match(r"--(\d\d)-?(\d\d)", v)
            when = parse_when("2000" + m.group(1) + m.group(2)) if m else parse_when(v[:10] if "-" in v else v[:8])
            p.birthday = when.date() if isinstance(when, datetime.datetime) else when
            p.no_year = bool(m) or "X-APPLE-OMIT-YEAR" in ln.params
            if when is None:
                extra.append(ln)
        elif n == "NOTE":
            p.notes = unescape(v)
        elif n == "CATEGORIES":
            p.group = ", ".join(split(v, ","))
        elif n == "UID":
            p.uid = v
    p.uid = p.uid or secrets.token_hex(12)
    p.phones, p.emails, p.extra = tuple(phones), tuple(emails), tuple(extra)
    if addresses:
        p.address = addresses[0][1]
        p.more_addresses = tuple(addresses[1:])
    if not (p.last or p.first) and p.name:
        parts = p.name.split()
        if len(parts) == 2:
            p.first, p.last = parts
        elif p.name != p.org:
            p.first = p.name
    if p.name == " ".join(x for x in (p.first, p.middle, p.last) if x) or p.name == p.org:
        p.name = ""
    return p


def dump(people, extra=()):
    out = []
    for p in people:
        lines = [Line("VERSION", "3.0"), Line("UID", p.uid), Line("FN", escape(p.full or p.shown)),
                 Line("N", ";".join(escape(x) for x in (p.last, p.first, p.middle, p.prefix, p.suffix)))]
        for name, v in (("ORG", p.org), ("TITLE", p.job), ("URL", p.url), ("NOTE", p.notes)):
            if v:
                lines.append(Line(name, escape(v)))
        for name, values in (("TEL", p.phones), ("EMAIL", p.emails)):
            for kind, v in values:
                lines.append(Line(name, escape(v), {"TYPE": [kind.upper()]} if kind else {}))
        for kind, a in ((("", p.address),) if any(p.address) else ()) + tuple(p.more_addresses):
            lines.append(Line("ADR", ";;" + ";".join(escape(x) for x in a), {"TYPE": [kind.upper()]} if kind else {}))
        if p.birthday:
            lines.append(Line("BDAY", ("--%02d%02d" % (p.birthday.month, p.birthday.day)) if p.no_year else p.birthday.isoformat()))
        if p.group:
            lines.append(Line("CATEGORIES", ",".join(escape(c.strip()) for c in p.group.split(","))))
        write(("VCARD", lines + list(p.extra)), out)
    return ("\r\n".join(fold(ln) for ln in out) + ("\r\n" if out else "")).encode("utf-8", "replace")


# ================================================================ tables
# headings in tables of other programs -> field
_HEADS = {
    "first": "first name|given name|имя|prénom|prenom",
    "last": "last name|family name|surname|фамилия|nom de famille|nom",
    "middle": "middle name|additional name|отчество|deuxième prénom",
    "name": "name|full name|display name|фио|полное имя|имя и фамилия|контакт|nom complet",
    "org": "organization|organisation|company|organization name|organization 1 - name|организация|компания|фирма|société",
    "job": "title|job title|position|organization title|organization 1 - title|должность|fonction|poste",
    "phone": "phone|mobile|phone 1|phone 2|mobile phone|home phone|business phone|telephone|phone 1 - value|phone 2 - value|"
             "phone 3 - value|телефон|телефон 2|мобильный|мобильный телефон|рабочий телефон|домашний телефон|téléphone|téléphone 2|portable",
    "email": "email|email 2|e-mail|e-mail 2|mail|e-mail address|e-mail 1 - value|e-mail 2 - value|email address|почта|"
             "эл. почта|эл. почта 2|электронная почта|courriel|courriel 2",
    "street": "street|address|home street|business street|address 1 - street|address 1 - formatted|улица|адрес|rue|adresse",
    "city": "city|home city|business city|address 1 - city|город|ville",
    "region": "region|state|home state|address 1 - region|область|регион|région",
    "code": "postal code|zip|zip code|home postal code|address 1 - postal code|индекс|почтовый индекс|code postal",
    "country": "country|home country|home country/region|address 1 - country|страна|pays",
    "url": "website|web page|url|site|website 1 - value|сайт|site web",
    "birthday": "birthday|date of birth|день рождения|дата рождения|anniversaire|date de naissance",
    "group": "group|category|categories|labels|группа|категория|groupe|catégorie",
    "notes": "notes|note|comment|заметки|примечание|комментарий|remarques",
}
_HEAD = {h: f for f, hs in _HEADS.items() for h in hs.split("|")}


def from_table(rows):
    """People from a table with headings; [] if the headings say nothing."""
    if not rows:
        return []
    heads = [_HEAD.get(str(h).strip().lstrip("\ufeff").lower()) for h in rows[0]]
    if not any(heads):
        return []
    out = []
    for row in rows[1:]:
        v = {}
        phones, emails = [], []
        for h, cell in zip(heads, row):
            cell = str(cell).strip()
            if not h or not cell:
                continue
            if h == "phone":
                phones += [("", c.strip()) for c in cell.split(":::")]
            elif h == "email":
                emails += [("", c.strip()) for c in cell.split(":::")]
            else:
                v.setdefault(h, cell)
        if not (v or phones or emails):
            continue
        address = tuple(v.pop(k, "") for k in ("street", "city", "region", "code", "country"))
        day = v.pop("birthday", None)
        p = Person(phones=tuple(phones), emails=tuple(emails), address=address,
                   birthday=parse_date(day) if day else None, **v)
        if p.name and not (p.first or p.last):
            parts = p.name.split()
            p.first, p.last = (parts[0], parts[1]) if len(parts) == 2 else (p.name, "")
        if p.name in (" ".join(x for x in (p.first, p.middle, p.last) if x), p.org):
            p.name = ""
        out.append(p)
    return out


class Book(FileDoc):
    """An address book."""

    EXT = ".vcf"
    kind = "contacts"

    def __init__(self, path=None):
        super().__init__(path)
        self.people = {}            # number: Person
        self.extra = []
        self._last = 0

    def load(self, data, ext):
        people, self.extra = read(data)
        self.people = dict(enumerate(people, 1))
        self._last = len(people)

    def dump(self, ext):
        return dump(self.people.values(), self.extra)

    def is_empty(self):
        return not self.people

    def add(self, person):
        self._last += 1
        self.put(self.people, self._last, person)
        return self._last

    def sorted(self):
        return sorted(self.people.items(), key=lambda e: e[1].shown.lower().replace("ё", "е"))


def own(office):
    return peek(office, "contacts", "contacts", "contacts.vcf", Book)


def birthdays(office, cache={}):
    """[(-number, Item)] for the calendar."""
    book = own(office)
    if book is None:
        return ()
    key = id(book), book.edits
    if cache.get("key") != key:
        out = []
        for n, p in book.people.items():
            if p.birthday:
                title = _("Birthday: %s") % p.full
                out.append((-n, Item(uid="birthday-%d" % n, title=title, start=p.birthday, rule="FREQ=YEARLY", birthday=True)))
        cache["key"], cache["items"] = key, out
    return cache["items"]


def kinds():
    return [("cell", _("mobile")), ("work", _("work")), ("home", _("home")), ("fax", _("fax")), ("", _("other"))]


class Contacts(PersonalApp):
    NAME = "contacts"
    TITLE = N_("Contacts")
    TITLE_OWN = N_("My contacts")
    KEY, FILE = "contacts", "contacts.vcf"
    DOC = Book
    OPEN = (".vcf", ".vcard")
    SAVE = ((".vcf", "vCard"),)
    FKEYS = [("1", N_("Help"), "help"), ("2", N_("Save"), "save"), ("3", N_("Open"), "open"),
             ("4", N_("Edit"), "edit"), ("5", N_("Group"), "groups"), ("6", N_("Letter"), "letter"),
             ("7", N_("Search"), "find"), ("8", N_("Delete"), "delete"), ("9", N_("New"), "new_person"),
             ("10", N_("Menu"), "menu")]
    KEYS = {"F4": "edit", "F5": "groups", "F6": "letter", "F8": "delete", "F9": "new_person", "Ins": "new_person",
            "C-n": "new_person", "Del": "delete", "C-d": "duplicate"}
    MENU_ALT = ["f", "e", "s", "v", "w", "h"]

    def __init__(self, office):
        super().__init__(office)
        self.sel = None             # number of the chosen record
        self.top = 0
        self.query = ""             # what is typed narrows the list
        self.group = None
        self.zones = []

    def all_menus(self):
        return [
            (_("&File"), [
                (_("&Open another address book..."), "F3", "open"),
                (_("&Import vCard or CSV into my contacts..."), "", "import"),
                (_("Save &as..."), "S-F2", "save_as"), (_("Encr&ypt with password..."), "", "password"),
                (_("&Where my contacts are kept..."), "", "place"), None,
                (_("&Export to CSV, HTML..."), "", "export"), (_("&Labels for envelopes..."), "", "labels"),
                (_("&Print..."), "C-p", "print"), None,
                (_("&Close window"), "C-w", "close"), (_("E&xit"), "M-x", "quit")]),
            (_("&Edit"), [
                (_("&New contact..."), "F9", "new_person"), (_("&Edit..."), "F4", "edit"),
                (_("Dupl&icate"), "C-d", "duplicate"), (_("&Delete"), "F8", "delete"), None,
                (_("&Undo"), "C-z", "undo"), (_("&Redo"), "C-y", "redo"), None,
                (_("&Copy the card"), "C-c", "copy"), (_("Copy the e&mail"), "", "copy_email"),
                (_("Copy the &phone"), "", "copy_phone"), (_("All emails of the &list"), "", "copy_emails"), None,
                (_("&Join duplicates..."), "", "merge")]),
            (_("&Search"), [(_("&Find..."), "F7", "find"), (_("&Group..."), "F5", "groups"),
                            (_("&Birthdays ahead"), "", "birthdays")]),
            (_("&Tools"), [(_("&Letter to the person"), "F6", "letter")]),
            (_("&View"), self.view_items()),
            self.window_menu(),
            self.help_menu(),
        ]

    # ================================================================ data
    def rows(self):
        words = self.query.lower().split()
        out = []
        for n, p in self.doc.sorted():
            if self.group is not None and self.group not in [g.strip() for g in p.group.split(",")]:
                continue
            text = p.search() if words else ""
            if all(w in text for w in words):
                out.append((n, p))
        return out

    def current(self):
        """(number, person) or None"""
        rows = self.rows()
        if not rows:
            return None
        for n, p in rows:
            if n == self.sel:
                return n, p
        return rows[0]

    def card(self, p):
        """[(label or "", text)]"""
        out = []
        names = dict(kinds())
        for label, v in ((_("Organization"), p.org if p.org != p.shown else ""), (_("Position"), p.job)):
            if v:
                out.append((label, v))
        for kind, v in p.phones:
            out.append((_("Phone") + (", " + names[kind] if names.get(kind) and kind else ""), v))
        for _k, v in p.emails:
            out.append((_("Email"), v))
        for i, ln in enumerate(p.address_lines):
            out.append((_("Address") if i == 0 else "", ln))
        for _k, a in p.more_addresses:
            out.append((_("Address"), ", ".join(Person(uid="-", address=a).address_lines)))
        if p.url:
            out.append((_("Website"), p.url))
        if p.birthday:
            out.append((_("Birthday"), p.birthday_text() + self._age(p)))
        if p.group:
            out.append((_("Group"), p.group))
        for i, ln in enumerate(p.notes.split("\n") if p.notes else ()):
            out.append((_("Notes") if i == 0 else "", ln))
        return out

    @staticmethod
    def _age(p):
        if p.no_year:
            return ""
        t = datetime.date.today()
        n = t.year - p.birthday.year - ((t.month, t.day) < (p.birthday.month, p.birthday.day))
        return " (%s)" % (_("age: %d") % n) if 0 <= n < 130 else ""

    # ================================================================ drawing
    def draw_body(self, y, h, W):
        p, ui = self.pal, self.ui
        for i in range(h):
            ui.fill(y + i, 0, W, p["text"])
        rows = self.rows()
        cur = self.current()
        lw = max(24, min(44, W * 2 // 5))
        self.zones = []
        # what is typed
        ui.fill(y, 0, W, p["input"])
        x = ui.put(y, 1, _("Search:") + " ", p["linenum_cur"]) + 1
        ui.put(y, x, self.query, p["input"], lw)
        cursor = (y, min(W - 1, x + display_width(self.query)))
        right = _("Contacts: %d") % len(rows)
        if self.group is not None:
            right = self.group + "  " + right
        ui.put(y, W - display_width(right) - 1, right, p["special"])
        n = h - 1
        at = next((i for i, r in enumerate(rows) if cur and r[0] == cur[0]), 0)
        self.top = max(at - n + 1, min(self.top, at))
        self.top = max(0, min(self.top, len(rows) - n))
        self.page = n
        for i in range(n):
            ui.put(y + 1 + i, lw, "│", p["eof"])
            if self.top + i >= len(rows):
                continue
            num, person = rows[self.top + i]
            a = p["list_sel"] if num == cur[0] else p["text"]
            ui.fill(y + 1 + i, 0, lw, a)
            ui.put(y + 1 + i, 1, clip(person.shown, lw - 2)[0], a)
            self.zones.append((y + 1 + i, num))
        if len(rows) > n:
            ui._scrollbar(y + 1, lw, n, self.top, len(rows))
        if not rows:
            text = _("Nothing found. Esc - all contacts") if self.query or self.group is not None else \
                _("The address book is empty. F9 - a new contact, File - Import: vCard or CSV from the phone or mail.")
            for i, ln in enumerate(_wrap(text, lw - 4)[:n]):
                ui.put(y + 1 + i, 2, ln, p["special"])
            return cursor
        person = cur[1]
        x, w = lw + 2, W - lw - 3
        ui.put(y + 2, x, clip(person.full or person.shown, w)[0], p["syn_tag"])
        ui.put(y + 3, x, "─" * w, p["eof"])
        yy = y + 4
        card = self.card(person)
        lab = min(max([display_width(k) for k, _v in card] or [0]) + 2, w // 2)
        for label, text in card:
            ui.put(yy, x, clip(label, lab - 1)[0], p["special"]) if yy < y + h else None
            for ln in _wrap(text, max(5, w - lab)) or [""]:
                if yy < y + h:
                    ui.put(yy, x + lab, ln, p["text"])
                yy += 1
        return cursor

    def status_left(self):
        return super().status_left() + "   " + _("Type to search   Enter - edit   F9 - new")

    # ================================================================ keys
    def on_key(self, k):
        rows = self.rows()
        cur = self.current()
        at = next((i for i, r in enumerate(rows) if cur and r[0] == cur[0]), 0)
        step = {"Up": -1, "Down": 1, "PgUp": -self.page, "PgDn": self.page, "Home": -len(rows), "End": len(rows)}.get(k)
        if step:
            if rows:
                self.sel = rows[max(0, min(at + step, len(rows) - 1))][0]
        elif k == "Enter":
            self.execute("edit" if rows else "new_person")
        elif k == "Backspace":
            self.query = self.query[:-1]
        elif k == "Esc":
            if self.query:
                self.query = ""
            else:
                self.group = None
        elif isinstance(k, tuple):
            self.query += k[1].strip().replace("\n", " ")
        elif isinstance(k, str) and len(k) == 1 and k.isprintable():
            if k != " " or self.query:
                self.query += k
                if not self.rows() and len(self.query) == 1 and not self.doc.people:
                    self.query = ""
        else:
            return False
        return True

    def on_click(self, y, x, bs):
        if bs & CLICK:
            for yy, n in self.zones:
                if yy == y and x < self.scr.getmaxyx()[1]:
                    if self.current()[0] == n and time.monotonic() - getattr(self, "_clicked", 0) < 0.5:
                        return self.cmd_edit()
                    self.sel = n
                    self._clicked = time.monotonic()
                    return

    def on_wheel(self, step, y, x):
        for _i in range(3):
            self.on_key("Down" if step > 0 else "Up")

    # ================================================================ commands
    def cmd_new(self):
        self.cmd_new_person()

    def cmd_find(self):
        self.query = ""
        self.message(_("Type a name, a phone or a word from the notes"))

    def _groups(self):
        return sorted({g.strip() for p in self.doc.people.values() for g in p.group.split(",") if g.strip()}, key=str.lower)

    def cmd_groups(self):
        names = self._groups()
        if not names:
            return self.message(_("There are no groups yet. Type the name of a group into a contact"))
        i = self.ui.choose(_("Group"), [_("All contacts")] + names, names.index(self.group) + 1 if self.group in names else 0)
        if i is not None:
            self.group = names[i - 1] if i else None

    def _form(self, title, p):
        phones = list(p.phones) + [("cell" if not p.phones else "work", ""), ("home", ""), ("", "")]
        emails = list(p.emails) + [("", "")] * 2
        street, city, region, code, country = p.address
        fields = [
            {"type": "edit", "name": "last", "label": _("&Last name:"), "value": p.last},
            {"type": "edit", "name": "first", "label": _("&First name:"), "value": p.first},
            {"type": "edit", "name": "middle", "label": _("&Middle name:"), "value": p.middle},
            {"type": "edit", "name": "org", "label": _("&Organization:"), "value": p.org},
            {"type": "edit", "name": "job", "label": _("&Position:"), "value": p.job}]
        np, ne = max(3, len(p.phones)), max(2, len(p.emails))
        names = dict(kinds())
        for i in range(np):
            kind = phones[i][0]
            fields.append({"type": "edit", "name": "tel%d" % i, "label": _("Phone") + " (%s):" % names.get(kind, _("other")),
                           "value": phones[i][1]})
        for i in range(ne):
            fields.append({"type": "edit", "name": "mail%d" % i, "label": _("Email") + (" %d:" % (i + 1) if i else ":"),
                           "value": emails[i][1]})
        fields += [
            {"type": "edit", "name": "street", "label": _("&Street, house:"), "value": street.replace("\n", ", ")},
            {"type": "edit", "name": "city", "label": _("&City:"), "value": city},
            {"type": "edit", "name": "region", "label": _("&Region:"), "value": region},
            {"type": "edit", "name": "code", "label": _("Postal co&de:"), "value": code},
            {"type": "edit", "name": "country", "label": _("Co&untry:"), "value": country},
            {"type": "edit", "name": "url", "label": _("&Website:"), "value": p.url},
            {"type": "edit", "name": "birthday", "label": _("&Birthday:"), "value": p.birthday_text()},
            {"type": "edit", "name": "group", "label": _("&Group:"), "value": p.group, "history": self._groups()},
            {"type": "text", "name": "notes", "label": _("&Notes:"), "value": p.notes, "rows": 3}]

        def check(v):
            if v["birthday"].strip() and self._birthday(v["birthday"]) is None:
                return _("This is not a date: %s") % v["birthday"]
            if not any(v[k].strip() for k in v):
                return _("The card is empty")
            return None

        v = self.ui.form(title, fields, 72, check=check)
        if v is None:
            return None
        v = {k: t.strip() for k, t in v.items()}
        day, no_year = self._birthday(v["birthday"]) or (None, False)
        address = (v["street"] if v["street"] != street.replace("\n", ", ") else street, v["city"], v["region"], v["code"], v["country"])
        same = (v["last"], v["first"], v["middle"]) == (p.last, p.first, p.middle)
        return p.copy(last=v["last"], first=v["first"], middle=v["middle"], org=v["org"], job=v["job"],
                      name=p.name if same else "",
                      phones=tuple((phones[i][0], v["tel%d" % i]) for i in range(np) if v["tel%d" % i]),
                      emails=tuple((emails[i][0], v["mail%d" % i]) for i in range(ne) if v["mail%d" % i]),
                      address=address, url=v["url"], birthday=day, no_year=no_year, group=v["group"], notes=v["notes"])

    @staticmethod
    def _birthday(text):
        """(date, is the year unknown) or None"""
        if not text.strip():
            return None
        d = parse_date(text, year=False)
        if d:
            if d > datetime.date.today() and d.year >= 2000 and not re.search(r"\d{4}", text):
                d = d.replace(year=d.year - 100)    # "12.05.31" is 1931
            return d, False
        d = parse_date(text)
        if d is None:       # 29.02 in an ordinary year
            m = re.match(r"\s*(\d+)([./])(\d+)", text)
            d = parse_date("%s%s%s%s2000" % (m.group(1), m.group(2), m.group(3), m.group(2))) if m else None
        return (d.replace(year=2000), True) if d else None

    def cmd_new_person(self):
        p = self._form(_("New contact"), Person(group=self.group or ""))
        if p:
            with self.doc.edit():
                self.sel = self.doc.add(p)
            self.query = ""

    def cmd_edit(self):
        cur = self.current()
        if not cur:
            return self.cmd_new_person()
        p = self._form(cur[1].shown, cur[1])
        if p:
            with self.doc.edit():
                self.doc.put(self.doc.people, cur[0], p)
            self.sel = cur[0]

    def cmd_duplicate(self):
        cur = self.current()
        if cur:
            p = self._form(_("New contact"), cur[1].copy(uid="", extra=()))
            if p:
                with self.doc.edit():
                    self.sel = self.doc.add(p)

    def cmd_delete(self):
        cur = self.current()
        if not cur:
            return
        rows = [n for n, _p in self.rows()]
        i = rows.index(cur[0])
        with self.doc.edit():
            self.doc.put(self.doc.people, cur[0], GONE)
        rows.pop(i)
        self.sel = rows[min(i, len(rows) - 1)] if rows else None
        self.message(_("Deleted: %s   Ctrl+Z - undo") % cur[1].shown)

    def _card_text(self, p):
        lines = [p.full or p.shown]
        lines += [(label + ": " if label else "  ") + text for label, text in self.card(p)]
        return "\n".join(lines)

    def cmd_copy(self):
        cur = self.current()
        if cur:
            self.set_clip(self._card_text(cur[1]))
            self.message(_("Copied"))

    def _copy_first(self, values):
        if values:
            self.set_clip(values[0][1])
            self.message(_("Copied: %s") % values[0][1])
        else:
            self.message(_("There is none in this card"))

    def cmd_copy_email(self):
        cur = self.current()
        self._copy_first(cur[1].emails if cur else ())

    def cmd_copy_phone(self):
        cur = self.current()
        self._copy_first(cur[1].phones if cur else ())

    def cmd_copy_emails(self):
        found = [p.emails[0][1] for _n, p in self.rows() if p.emails]
        self.set_clip(", ".join(found))
        self.message(_("Copied emails: %d") % len(found))

    def cmd_birthdays(self):
        t = datetime.date.today()
        out = []
        for n, p in self.doc.people.items():
            if p.birthday:
                d = add_months(p.birthday, 12 * (t.year - p.birthday.year))
                if d < t:
                    d = add_months(p.birthday, 12 * (t.year + 1 - p.birthday.year))
                out.append((d, p.full or p.shown, "" if p.no_year else _("turns %d") % (d.year - p.birthday.year), n))
        if not out:
            return self.message(_("No birthdays are written down yet"))
        out.sort()
        i = self.ui.choose(_("Birthdays ahead"), ["%s  %s  %s" % (fmt_date(d), name, age) for d, name, age, _n in out])
        if i is not None:
            self.query, self.group, self.sel = "", None, out[i][3]

    # ---------------------------------------------------------------- import and export
    def cmd_import(self):
        path = self.ui.file_dialog(_("Import into my contacts"), None)
        if not path:
            return
        try:
            if path.lower().endswith((".csv", ".tsv", ".txt")):
                from .sheetio import read_csv
                with open(path, "rb") as f:
                    new = from_table(read_csv(f.read()))
            else:
                with open(path, "rb") as f:
                    new = read(f.read())[0]
        except (OSError, FormatError) as e:
            return self.ui.message(_("Error"), _("Cannot open file:\n%s\n%s") % (path, e), error=True)
        if not new:
            return self.ui.message(_("Import"), _("No contacts were found in this file.\nThe first line of a table should have "
                                                  "headings: Name, Phone, Email..."), error=True)
        self.begin()
        have = {self._key(p) for p in self.doc.people.values()}
        fresh = [p for p in new if self._key(p) not in have]
        with self.doc.edit():
            for p in fresh:
                self.doc.add(p)
        self.message(_("Added: %d, were here already: %d") % (len(fresh), len(new) - len(fresh)))

    @staticmethod
    def _key(p):
        return p.shown.lower(), tuple(sorted(re.sub(r"\D", "", v)[-10:] for _k, v in p.phones)), \
            tuple(sorted(v.lower() for _k, v in p.emails))

    def cmd_merge(self):
        """People with the same name, phone or email become one record."""
        groups = []
        index = {}
        for n, p in self.doc.sorted():
            keys = [("n", p.shown.lower())] + [("t", re.sub(r"\D", "", v)[-10:]) for _k, v in p.phones] + \
                   [("e", v.lower()) for _k, v in p.emails]
            keys = [k for k in keys if k[1]]
            g = next((index[k] for k in keys if k in index), None)
            if g is None:
                g = []
                groups.append(g)
            g.append((n, p))
            for k in keys:
                index.setdefault(k, g)
        groups = [g for g in groups if len(g) > 1]
        if not groups:
            return self.message(_("No duplicates were found"))
        done = 0
        for g in groups:
            text = "\n".join("%s  %s" % (p.shown, ", ".join(v for _k, v in p.phones + p.emails)) for _n, p in g)
            r = self.ui.confirm(_("Join duplicates"), text + "\n" + _("Is this one person?"),
                                ((_("&Yes"), True), (_("&No"), False), (_("&Stop"), None)), cancel=None)
            if r is None:
                break
            if not r:
                continue
            with self.doc.edit():
                n, p = g[0]
                for m, other in g[1:]:
                    p = join(p, other)
                    self.doc.put(self.doc.people, m, GONE)
                self.doc.put(self.doc.people, n, p)
            done += 1
        self.message(_("Joined: %d") % done)

    def table(self):
        rows = [p.fields() for _n, p in self.rows()]
        if not rows:
            return []
        return [list(rows[0])] + [list(r.values()) for r in rows]

    def as_text(self):
        rows = [r[:1] + r[4:5] + r[6:7] + r[8:9] + r[11:12] for r in self.table()]
        return framed(rows)

    def cmd_export(self):
        import csv
        import io

        def make(ext):
            rows = self.table()
            if ext == ".csv":
                out = io.StringIO()
                csv.writer(out).writerows(rows)
                return ("\ufeff" + out.getvalue()).encode("utf-8")
            keep = [i for i in range(len(rows[0]))
                    if any(r[i] for r in rows[1:])] if rows else []
            from .markup import html_table
            return html_table(_("Contacts"), [[r[i] for i in keep] for r in rows]).encode("utf-8")
        self.export(_("Export"), ((".csv", "CSV"), (".html", "HTML")), make)

    def cmd_labels(self):
        """Addresses side by side, for sticky labels; opens in the text editor."""
        people = [p for _n, p in self.rows() if any(p.address)]
        if not people:
            return self.message(_("None of these contacts has an address"))
        v = self.ui.form(_("Labels for envelopes"), [
            {"type": "choice", "name": "cols", "label": _("&Labels in a row:"), "value": 3, "items": [(i, str(i)) for i in range(1, 5)]},
            {"type": "edit", "name": "width", "label": _("&Width of a label, letters:"), "value": "26"},
            {"type": "edit", "name": "height", "label": _("&Height of a label, lines:"), "value": "8"},
        ], check=lambda v: None if v["width"].strip().isdigit() and v["height"].strip().isdigit() and 5 <= int(v["width"]) <= 100
            and 3 <= int(v["height"]) <= 40 else _("Not a suitable number"))
        if v is None:
            return
        self.office.new_text(self, _("Labels"), labels(people, v["cols"], int(v["width"]), int(v["height"])))

    def cmd_letter(self):
        cur = self.current()
        if cur:
            p = cur[1]
            lines = [p.full] + ([p.org] if p.org and p.org != p.full else []) + p.address_lines
            self.office.new_text(self, p.shown, "\n".join(" " * 40 + ln for ln in lines) + "\n\n" +
                                 " " * 40 + fmt_date(datetime.date.today()) + "\n\n" + _("Dear %s,") % (
                                     " ".join(x for x in (p.first, p.middle) if x) or p.full) + "\n\n")


def join(a, b):
    """One person out of two records: what is missing in the first is taken from the second."""
    def both(x, y, key):
        have = {key(v) for _k, v in x}
        return x + tuple(e for e in y if key(e[1]) not in have)
    kw = {f: getattr(a, f) or getattr(b, f) for f in ("last", "first", "middle", "prefix", "suffix", "name", "org", "job",
                                                      "url", "birthday", "group")}
    notes = "\n".join(n for n in (a.notes, b.notes if b.notes != a.notes else "") if n)
    more = a.more_addresses + b.more_addresses
    address = a.address if any(a.address) else b.address
    if any(b.address) and b.address != address:
        more += (("", b.address),)
    return a.copy(phones=both(a.phones, b.phones, lambda v: re.sub(r"\D", "", v)[-10:]),
                  emails=both(a.emails, b.emails, str.lower), notes=notes, address=address, more_addresses=more,
                  no_year=a.no_year if a.birthday else b.no_year, extra=a.extra + b.extra, **kw)


def labels(people, cols, width, height):
    out = []
    for i in range(0, len(people), cols):
        blocks = []
        for p in people[i:i + cols]:
            lines = [ln for t in [p.full] + p.address_lines for ln in _wrap(t, width - 2)]
            blocks.append((lines + [""] * height)[:height])
        for r in range(height):
            out.append("".join(pad(b[r], width) for b in blocks).rstrip())
    return "\n".join(out) + "\n"


__all__ = ["Contacts", "Person", "Book", "read", "dump", "from_table", "hot_match", "time"]
