"""Files: what is written is read back the same, and by other programs too."""

import datetime
import io
import json
import struct
import zipfile
import zlib

import pytest

from dornix_office import agenda, contacts, converter, deck, markup, sheetio, templates
from dornix_office.base import FormatError
from dornix_office.cards import Cards, Field
from dornix_office.sheet import PLAIN, Cell, Workbook


def png(w=4, h=2, color=(255, 0, 0)):
    def chunk(kind, body):
        return struct.pack(">I", len(body)) + kind + body + struct.pack(">I", zlib.crc32(kind + body))
    rows = b"".join(b"\0" + bytes(color) * w for _i in range(h))
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0)) + \
        chunk(b"IDAT", zlib.compress(rows)) + chunk(b"IEND", b"")


# ================================================================ tables
def workbook():
    b = Workbook()
    s = b.sheet
    with b.edit():
        for r, row in enumerate([("Name", "Sum", "When"), ("Ann", 10.5, None), ("Боб", -3, None), ("=not a formula", True, None)]):
            for c, v in enumerate(row):
                b.set(s, r, c, Cell(v, PLAIN._replace(bold=r == 0), isinstance(v, str) and v.startswith("=")))
        b.set(s, 4, 1, Cell("=SUM(B2:B3)", PLAIN._replace(fmt="0.00", color="red", fill="yellow")))
        b.type_in(s, 1, 2, "2026-12-25")
        b.put(s.notes, (1, 1), "a note")
        b.assign(s, "freeze", (1, 0))
        b.assign(s, "merges", ((5, 0, 5, 2),))
        b.set_width(s, 0, 25)
        b.add_sheet("Second")
        b.type_in(b.sheet, 0, 0, "=Sheet1!B5*2")
    return b


@pytest.mark.parametrize("ext", [".xlsx", ".ods"])
def test_workbook_round_trip(ext):
    b = workbook()
    n = Workbook()
    n.load(b.dump(ext), ext)
    s, o = n.sheets[0], b.sheets[0]
    assert [x.name for x in n.sheets] == ["Sheet1", "Second"]
    assert {k: c.v for k, c in s.cells.items() if c.v is not None} == {k: c.v for k, c in o.cells.items()}
    assert s.cells[3, 0].text and not s.cells[3, 0].is_formula
    assert n.value(4, 1, s) == 7.5 and n.value(0, 0, n.sheets[1]) == 15
    st = s.cells[4, 1].style
    assert (st.color, st.fill, st.fmt) == ("red", "yellow", "0.00") and s.cells[0, 0].style.bold
    assert s.freeze == (1, 0) and s.merges == ((5, 0, 5, 2),) and s.notes == {(1, 1): "a note"}
    assert abs(s.widths[0] - 25) <= 1


def test_excel_shows_values_without_counting():
    openpyxl = pytest.importorskip("openpyxl")
    ws = openpyxl.load_workbook(io.BytesIO(workbook().dump(".xlsx")), data_only=True)["Sheet1"]
    assert ws["B5"].value == 7.5 and ws["C2"].value == datetime.datetime(2026, 12, 25)


def test_chart_round_trip():
    b = templates.new_book(templates.chart)
    n = Workbook()
    n.load(b.dump(".xlsx"), ".xlsx")
    assert n.sheet.charts[0].kind == "column" and n.chart_data(n.sheet, n.sheet.charts[0])[1] == b.chart_data(b.sheet, b.sheet.charts[0])[1]


def test_csv():
    b = Workbook()
    b.load("Имя;Сумма\r\nАня;1,5\r\n\"а;б\";007\r\n".encode("cp1251"), ".csv")
    assert b.value(0, 0) == "Имя" and b.value(1, 1) == 1.5 and b.value(2, 0) == "а;б"
    again = Workbook()
    again.load(b.dump(".csv"), ".csv")
    assert [again.value(r, 0) for r in range(3)] == ["Имя", "Аня", "а;б"]
    assert sheetio.read_csv(b"a,b\n1,2\n") == [["a", "b"], ["1", "2"]]


@pytest.mark.parametrize("cls, ext", [(Workbook, ".xlsx"), (Workbook, ".ods"), (deck.Deck, ".pptx"), (deck.Deck, ".odp"), (Cards, ".dxdb")])
@pytest.mark.parametrize("data", [b"PK\3\4 broken", b"text", b"\0" * 100])
def test_damaged_files(cls, ext, data, tmp_path):
    f = tmp_path / ("a" + ext)
    f.write_bytes(data)
    with pytest.raises(FormatError):
        cls().open(str(f))


def test_zip_bomb_is_refused():
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("word/document.xml", b" " * (300 << 20))
    with pytest.raises(FormatError):
        markup.read_document(out.getvalue())


# ================================================================ documents
TEXT = """\
# Title

Plain **bold** *italic* ***both*** ~~struck~~ <u>under</u> `code` [link](https://example.com/a_b).

-> right

-> **center** <-

- one
   - deep
- two

3. three
4. four

> quoted text

| Name | Sum |
|------|----:|
| Ann  |  10 |

```
x = 1
  y
```

Signature: ______________ and snake_case_name

\\newpage

## End"""


@pytest.mark.parametrize("write", [markup.to_docx, markup.to_odt])
def test_document_round_trip(write):
    blocks = markup.parse(TEXT)
    assert markup.show(blocks) == TEXT
    back, _title, lost = markup.read_document(write(blocks, "T"))
    assert markup.show(back) == TEXT and not lost


# ================================================================ slides
def test_slides(tmp_path):
    (tmp_path / "p.png").write_bytes(png())
    md = "# Hello\n\nby **me**\n\n---\n\n## List\n\n- one\n   - deep\n\nNote:\nsay it\n\n---\n\n## Two\n\n- left\n\n|||\n\n![pic](p.png)\n\n---\n\n" \
         "## Table\n\n| a   | b   |\n|-----|-----|\n| 1   | 2   |\n\n```\ncode\n```"
    d = deck.Deck(str(tmp_path / "a.md"))
    d.slides = deck.from_markdown(md)
    assert deck.to_markdown(d.slides) == md and d.slides[0].cover and d.slides[1].notes == "say it"
    d.theme = "Blue"
    n = deck.Deck()
    n.load(d.dump(".pptx"), ".pptx")
    assert deck.to_markdown(n.slides).replace("image1.png", "p.png") == md and n.theme == "Blue" and not n.lossy
    assert n.media["image1.png"] == png()
    page = d.dump(".html").decode()
    assert "data:image/png;base64," in page and page.count("<section") == 4


def test_powerpoint_reads_slides(tmp_path):
    pptx = pytest.importorskip("pptx")
    d = templates.new_deck(templates.talk)
    p = pptx.Presentation(io.BytesIO(d.dump(".pptx")))
    assert len(p.slides) == len(d.slides) and p.slides[1].shapes.title.text == "The problem"
    assert p.slides[2].notes_slide.notes_text_frame.text.startswith("Tell a short story")


# ================================================================ database
def cards():
    d = Cards()
    d.fields = (Field(name="Thing"), Field(name="Price", type="money"), Field(name="Count", type="number"),
                Field(name="Bought", type="date"), Field(name="Cost", type="formula", formula="[Price]*[Count]"), Field(name="Ok", type="bool"))
    with d.edit():
        for row in (("Lamp", 100, 2, datetime.date(2026, 1, 5), None, True), ("Chair", 50.5, 4, None, None, False), ("Table", 300, 1, None, None, None)):
            d.add(row)
    return d


def test_database():
    d = cards()
    n = Cards()
    n.load(d.dump(".dxdb"), ".dxdb")
    assert n.records == d.records and [n.value(i, 4) for i in n.records] == [200, 202, 300]
    assert json.loads(d.dump(".dxdb"))["format"] == "dornix-database"
    n.filter = (("Cost", ">", "200"),)
    n.sorting = (("Price", True),)
    n.changed()
    assert [n.records[i][0] for i in n.shown()] == ["Table", "Chair"]
    again = Cards()
    again.load(d.workbook().dump(".xlsx"), ".xlsx")
    assert [f.name for f in again.fields][:2] == ["Thing", "Price"] and len(again.records) == 3


def test_dbase():
    head = struct.pack("<BBBBIHH20x", 3, 126, 12, 25, 2, 32 + 2 * 32 + 1, 1 + 10 + 6)
    fields = b"".join(struct.pack("<11sc4xBB14x", n, t, w, dec) for n, t, w, dec in ((b"NAME", b"C", 10, 0), (b"SUM", b"N", 6, 2)))
    data = head + fields + b"\r" + b" Ann       " + b" 10.50" + b"*Gone      " + b"  1.00" + b"\x1a"
    d = Cards()
    d.load(data, ".dbf")
    assert list(d.records.values()) == [("Ann", 10.5)]


# ================================================================ calendar and contacts
def test_calendar():
    a = agenda.Agenda()
    start = datetime.datetime(2026, 1, 31, 10)
    with a.edit():
        a.add(agenda.Item(title="Pay; the, bill\\", start=start, end=start + datetime.timedelta(hours=1), rule="FREQ=MONTHLY", alarm=15, place="Дом"))
        a.add(agenda.Item(title="Trip", start=datetime.date(2026, 3, 1), end=datetime.date(2026, 3, 4)))
    b = agenda.Agenda()
    b.load(a.dump(".ics"), ".ics")
    one = [it for it in b.items.values() if it.alarm == 15][0]
    assert one.title == "Pay; the, bill\\" and one.place == "Дом" and one.start == start
    days = b.between(datetime.date(2026, 1, 1), datetime.date(2026, 6, 1))
    assert sorted(d for d, v in days.items() for _s, _n, it in v if it.rule) == [datetime.date(2026, m, 31) for m in (1, 3, 5)]
    assert sum(1 for v in days.values() for _s, _n, it in v if it.title == "Trip") == 3


def test_calendar_lines_are_short():
    a = agenda.Agenda()
    with a.edit():
        a.add(agenda.Item(title="Ж" * 200, start=datetime.date(2026, 3, 1), end=datetime.date(2026, 3, 2)))
    assert max(map(len, a.dump(".ics").split(b"\r\n"))) <= 75


def test_contacts():
    text = "BEGIN:VCARD\r\nVERSION:3.0\r\nN:Иванов;Иван;Петрович;;\r\nFN:Иван Иванов\r\nTEL;TYPE=CELL:+7 900 000-00-00\r\nEMAIL:i@example.com\r\n" \
           "BDAY:1990-05-06\r\nX-ODD:keep me\r\nEND:VCARD\r\n"
    b = contacts.Book()
    b.load(text.encode(), ".vcf")
    n = contacts.Book()
    n.load(b.dump(".vcf"), ".vcf")
    p = list(n.sorted())[0]
    p = p[1] if isinstance(p, tuple) else p
    assert "Иванов" in p.shown and b"X-ODD:keep me" in b.dump(".vcf")
    people = contacts.from_table([["Name", "Phone", "Email"], ["Ann Lee", "123", "a@example.com"]])
    assert len(people) == 1 and "Lee" in people[0].shown


# ================================================================ templates and conversion
@pytest.mark.parametrize("lang", ["en", "ru", "fr"])
def test_templates(lang):
    from ded.i18n import set_language
    from dornix_office.formula import XlError
    set_language(lang)
    for program, _name, make in templates.ALL:
        if program == "sheets":
            b = templates.new_book(make)
            assert not [k for k in b.sheet.cells if isinstance(b.value(*k), XlError)]
        elif program == "writer":
            text = templates.fill_text(make)
            again = markup.show(markup.parse(text))
            assert [ln for ln in again.split("\n") if ln.strip()] == [ln for ln in text.split("\n") if ln.strip()]
        else:
            assert len(templates.new_deck(make).slides) == 6


def test_loan_is_paid_off():
    b = templates.new_book(templates.loan)
    assert b.value(7, 1) == pytest.approx(33214.31, abs=0.01) and b.value(47, 5) == pytest.approx(0, abs=0.01) and b.value(48, 0) == ""


def test_convert(tmp_path, capsys):
    src = tmp_path / "a.csv"
    src.write_text("Name,Sum\nAnn,10\n")
    for name in ("a.xlsx", "a.ods", "a.html", "a.tsv", "a.dxdb"):
        assert converter.run(str(src), str(tmp_path / name)) == 0 and (tmp_path / name).stat().st_size
    assert converter.run(str(tmp_path / "a.dxdb"), str(tmp_path / "b.csv")) == 0
    assert "Ann" in (tmp_path / "b.csv").read_text(encoding="utf-8-sig")
    assert converter.run(str(src), str(tmp_path / "a.xlsx")) == 1        # never over a file that exists
    assert converter.run(str(src), str(tmp_path / "a.docx")) == 1
    md = tmp_path / "t.md"
    md.write_text("# A\n\ntext\n")
    for name in ("t.docx", "t.odt", "t.html", "t.pptx"):
        assert converter.run(str(md), str(tmp_path / name)) == 0
    assert converter.run(str(tmp_path / "t.docx"), str(tmp_path / "u.md")) == 0
    assert (tmp_path / "u.md").read_text() == "# A\n\ntext\n"
