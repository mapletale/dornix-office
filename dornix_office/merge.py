"""Letters from one text and a list: {{Name}} is replaced by the name from every record."""

import datetime
import os
import re

from ded.i18n import _

from .base import FormatError, ext_of
from .dates import fmt_date

_FIELD = re.compile(r"\{\{\s*([^{}\n]+?)\s*\}\}")


def fields(text):
    """Names of the fields in the text, each once."""
    return list(dict.fromkeys(_FIELD.findall(text)))


def fill(text, record):
    """Put a record into the text. A line that has only empty fields is left out."""
    values = {str(k).lower(): "" if v is None else str(v) for k, v in record.items()}
    values.setdefault(_("Today").lower(), fmt_date(datetime.date.today()))
    out = []
    for line in text.split("\n"):
        found = _FIELD.findall(line)
        new = _FIELD.sub(lambda m: values.get(m.group(1).lower(), ""), line)
        if found and not new.strip(" ,.;:-"):
            continue
        out.append(new)
    return "\n".join(out)


def contacts(app, by_group):
    from . import contacts as book_
    book = book_.own(app.office)
    if book is None or not book.people:
        raise FormatError(_("The address book is empty."))
    people = [p for _n, p in book.sorted()]
    name = _("My contacts")
    if by_group:
        groups = sorted({g.strip() for p in people for g in p.group.split(",") if g.strip()}, key=str.lower)
        if not groups:
            raise FormatError(_("There are no groups in the address book."))
        i = app.ui.choose(_("Group"), groups)
        if i is None:
            raise FormatError(_("No group was chosen."))
        name = groups[i]
        people = [p for p in people if name in [g.strip() for g in p.group.split(",")]]
    return name, [p.fields() for p in people]


def table(app, path):
    """(name, records) of a file with a table: the first line has the names of the fields."""
    ext = ext_of(path)
    if ext in (".dxdb", ".dbf"):
        from .database import Cards
        d = Cards()
        d.open(path, lambda data: app._unlock(data, os.path.basename(path)))
        rows = d.table()
    elif ext in (".vcf", ".vcard"):
        from .contacts import read
        with open(path, "rb") as f:
            return os.path.basename(path), [p.fields() for p in read(f.read())[0]]
    else:
        from .sheet import Workbook
        d = Workbook()
        d.open(path, lambda data: app._unlock(data, os.path.basename(path)))
        s = d.sheet
        h, w = s.size()
        rows = d.rows_text(s, (0, 0, h - 1, w - 1)) if s.cells else []
    rows = [r for r in rows if any(str(c).strip() for c in r)]
    if len(rows) < 2:
        return os.path.basename(path), []
    heads = [str(h).strip() or _("Column %d") % (i + 1) for i, h in enumerate(rows[0])]
    return os.path.basename(path), [dict(zip(heads, r)) for r in rows[1:]]
