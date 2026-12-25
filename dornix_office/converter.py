"""Conversion without a window: dornix budget.xlsx -c budget.csv"""

import os
import sys

from ded import crypt, encodings
from ded.buffer import store
from ded.i18n import _

from . import formats, markup
from .base import FormatError, ext_of, readable

TABLES = formats.TABLES + formats.OFFICE_TABLES
SLIDES = formats.SLIDES + formats.OFFICE_SLIDES
TEXTS = formats.DOCUMENTS + formats.OFFICE_DOCUMENTS + (".md", ".markdown", ".txt", ".html", ".htm", ".xhtml")


def convert(data, ext, to, path=None):
    """Bytes of a file with one extension as bytes of a file with another."""
    from .shell import convert as by_office
    if ext == ".dxdb" or ext == ".dbf":
        from .cards import Cards
        d = Cards(path)
        d.load(data, ext)
        return data if to == ext else d.dump(to) if to == ".dxdb" else table(d.workbook(), to)
    if ext == ".xml" or ext in (".doc", ".xls", ".ppt"):        # these names say little about the content
        kind = formats.FAMILY.get(formats.open_up(data, ext)[0])
        ext = {"writer": ".doc", "sheets": ".xls", "slides": ".ppt"}.get(kind, ext)
    if ext in TABLES or ext in (".html", ".htm", ".xhtml") and to in formats.TABLES + (".dxdb",):
        from .sheet import Workbook
        d = Workbook(path)
        d.load(data, ext)
        if to == ".dxdb":
            from .cards import Cards
            d = Cards(path)
            d.load(data, ext)
            return d.dump(to)
        return table(d, to)
    if ext in SLIDES or ext in (".md", ".markdown") and to == ".pptx":
        from .deck import Deck
        d = Deck(path)
        d.load(data, ext)
        if to == ".pdf":
            return by_office(d.dump(".pptx"), ".pptx", to)
        if to in (".pptx", ".md", ".html"):
            return d.dump(to)
        if to in (".ppt", ".odp"):
            return by_office(d.dump(".pptx"), ".pptx", to)
        if to == ".txt":
            return d.dump(".md")
    if ext in TEXTS:
        if ext not in (".md", ".markdown", ".txt"):
            blocks, title, _lost = formats.read_document(data, ext)
        else:
            blocks, title = markup.parse(encodings.decode(data)[0].lstrip("\ufeff").replace("\r\n", "\n")), ""
        if to == ".docx":
            return markup.to_docx(blocks, title)
        if to == ".odt":
            return markup.to_odt(blocks, title)
        if to == ".rtf":
            from . import rtf
            return rtf.write(blocks, title)
        if to == ".doc":
            return by_office(markup.to_docx(blocks, title), ".docx", to)
        if to == ".html":
            name = title or os.path.splitext(os.path.basename(path or ""))[0] or _("Untitled")
            return markup.to_html(blocks, name).encode("utf-8", "replace")
        if to in (".md", ".txt"):
            return (markup.show(blocks).rstrip("\n") + "\n").encode("utf-8", "replace")
        if to == ".pdf":
            return by_office(markup.to_docx(blocks, title), ".docx", to)
    if ext == ".vcf" and to == ".csv" or ext == ".csv" and to == ".vcf":
        raise FormatError(_("Open the file in the address book for this."))
    raise FormatError(_("Cannot convert %s to %s") % (ext or _("a file without extension"), to or _("a file without extension")))


def table(book, to):
    from . import sheetio
    from .shell import convert as by_office
    if to in (".xlsx", ".ods", ".csv", ".tsv"):
        return book.dump(to)
    if to == ".html":
        return sheetio.dump_html(book)
    if to in (".pdf", ".xls"):
        return by_office(sheetio.dump_xlsx(book), ".xlsx", to)
    raise FormatError(_("Cannot convert %s to %s") % (_("a table"), to or _("a file without extension")))


def run(src, dst):
    """Return the exit code."""
    try:
        with open(src, "rb") as f:
            data = f.read()
        if crypt.is_encrypted(data):
            raise FormatError(_("The file is encrypted: open it in the office and save it as another one"))
        if os.path.exists(dst):
            raise FormatError(_("The file exists already"))
        try:
            out = convert(data, ext_of(src), ext_of(dst), src)
        except (FormatError, OSError):
            raise
        except Exception as e:      # a damaged file can break any reader in any way
            raise FormatError(str(e) or type(e).__name__)
        store(dst, out, lambda: None)
    except (OSError, FormatError) as e:
        sys.stderr.write("dornix: %s: %s\n" % (dst if isinstance(e, FormatError) and os.path.exists(dst) else src, readable(e)))
        return 1
    print(_("Written: %s") % dst)
    return 0
