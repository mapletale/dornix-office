"""Files of other programs. files.zip has what LibreOffice made of three small files of ours."""

import io
import os
import struct
import zipfile

import pytest

from dornix_office import converter, deck, formats, gridfiles, markup, rtf, sheetio
from dornix_office.base import FormatError
from dornix_office.cards import Cards
from dornix_office.sheet import Workbook

FILES = zipfile.ZipFile(os.path.join(os.path.dirname(__file__), "files.zip"))

TEXT = """\
# Отчёт о работе

Первый абзац: **жирный**, *курсив* и [ссылка](https://example.com/a).

## Список

- один
- два
   - глубже
- три

1. первый
2. второй

-> по центру <-

| Товар | Цена |
|-------|-----:|
| Чай   |  120 |
| Café  |   80 |

\\newpage

Последний абзац."""


@pytest.fixture(autouse=True)
def alone(monkeypatch):
    """Our own readers must do: LibreOffice may not help."""
    from ded import export
    monkeypatch.setattr(export, "office_binary", lambda: None)


def shown(data, ext):
    return markup.show(formats.read_document(data, ext)[0]).strip()


def values(data, ext):
    b = Workbook("x" + ext)
    b.load(data, ext)
    s = b.sheets[0]
    h, w = s.size()
    return [[b.value(r, c, s) for c in range(w)] for r in range(h)]


# ================================================================ texts
@pytest.mark.parametrize("ext", [".doc", ".rtf", ".odt", ".fodt", ".html", ".xml"])
def test_documents(ext):
    data = FILES.read("text" + ext)
    assert shown(data, ext) == TEXT
    assert formats.read_document(data, ext)[1] == "Отчёт"
    assert shown(data, ".doc") == TEXT              # the content says what it is, not the name


def test_pdf():
    blocks, title, lost = formats.read_document(FILES.read("text.pdf"), ".pdf")
    text = markup.show(blocks)
    assert title == "Отчёт" and lost
    assert text.startswith("# Отчёт о работе\n\nПервый абзац: **жирный**, *курсив* и ссылка.\n\n## Список\n\n- один\n- два\n   - глубже\n- три")
    assert "| Чай   | 120  |" in text and text.rstrip().endswith("Последний абзац.")


def test_rtf_round_trip():
    blocks = markup.parse(TEXT + "\n\n> quotation\n\n---\n\n```\na  b\n{\\}\n```\n\n~~old~~ <u>new</u>")
    assert markup.show(rtf.read(rtf.write(blocks, "Имя \\ {x}"))[0]) == markup.show(blocks)
    assert rtf.read(rtf.write(blocks, "Имя \\ {x}"))[1] == "Имя \\ {x}"


def test_web_pages():
    page = b"""<html><head><title>T &amp; t</title><style>p {color: red}</style></head><body><h2>Head</h2><p>One<br>two <b>bold</b>
      <a href="http://x.org/">link</a><p>Next<ul><li>a<li>b<ol><li>c</ol></ul><script>no()</script><div style="display:none">no</div>
      <table><tr><th>A<th>B<tr><td>1<td align=right>2</table><pre>x
  y</pre></body></html>"""
    assert shown(page, ".doc") == ("## Head\n\nOne  \ntwo **bold** [link](http://x.org/)\n\nNext\n\n- a\n- b\n   1. c\n\n"
                                   "| A   |   B |\n|-----|----:|\n| 1   |   2 |\n\n```\nx\n  y\n```")
    archive = (b"MIME-Version: 1.0\nContent-Type: multipart/related; boundary=\"b\"\n\n--b\nContent-Type: text/html; charset=\"windows-1251\"\n"
               b"Content-Transfer-Encoding: quoted-printable\n\n<p>=CF=F0=E8=E2=E5=F2</p>\n--b--\n")
    assert shown(archive, ".mht") == "Привет"


def test_notes_and_frames():
    w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    parts = {"[Content_Types].xml": "<Types/>",
             "word/document.xml": '<w:document %s><w:body><w:p><w:r><w:t>Text</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r>'
             '<w:r><w:pict><w:txbxContent><w:p><w:r><w:t>In a frame</w:t></w:r></w:p></w:txbxContent></w:pict></w:r></w:p></w:body></w:document>' % w,
             "word/footnotes.xml": '<w:footnotes %s><w:footnote w:id="2"><w:p><w:r><w:t> A note</w:t></w:r></w:p></w:footnote></w:footnotes>' % w}
    data = markup._zip(dict(parts))
    assert shown(data, ".docx") == "Text[1]\n\nIn a frame\n\n---\n\n[1] A note"
    # the same with the names of the ISO standard, and cut off before the end
    strict = {n: t.replace("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "http://purl.oclc.org/ooxml/wordprocessingml/main")
              for n, t in parts.items()}
    assert shown(markup._zip(strict), ".docx") == shown(data, ".docx")
    assert shown(data[:data.index(b"PK\1\2")], ".docx") == shown(data, ".docx")


def test_openoffice_1():
    ns = " ".join('xmlns:%s="http://openoffice.org/2000/%s"' % (n, n) for n in ("office", "style", "text", "table"))
    head = '<!DOCTYPE office:document-content PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "office.dtd">'
    text = head + ('<office:document-content %s xmlns:fo="http://www.w3.org/1999/XSL/Format" office:class="text"><office:automatic-styles>'
                   '<style:style style:name="T1" style:family="text"><style:properties fo:font-weight="bold"/></style:style></office:automatic-styles>'
                   '<office:body><text:h text:level="1">Head</text:h><text:p>A <text:span text:style-name="T1">word</text:span></text:p>'
                   '<text:unordered-list><text:list-item><text:p>one</text:p></text:list-item></text:unordered-list></office:body>'
                   '</office:document-content>' % ns)
    assert shown(markup._zip({"content.xml": text}), ".sxw") == "# Head\n\nA **word**\n\n- one"
    table = head + ('<office:document-content %s office:class="spreadsheet"><office:body><table:table table:name="S"><table:table-row>'
                    '<table:table-cell table:value-type="float" table:value="2"><text:p>2</text:p></table:table-cell>'
                    '<table:table-cell table:value-type="float" table:formula="=[.A1]*3" table:value="6"/></table:table-row></table:table>'
                    '</office:body></office:document-content>' % ns)
    assert values(markup._zip({"content.xml": table}), ".sxc") == [[2, 6]]


# ================================================================ tables
SHEET = [["Товар", "Кол-во", "Цена", "Сумма"], ["Яблоки", 3, 12.5, 37.5], ["Груши", 10, 7.25, 72.5], ["Café", 2, 100, 200],
         [None, None, None, 310], [46016, None, None, None], [True, None, None, None]]


@pytest.mark.parametrize("name", ["sheet.xls", "sheet.ods", "sheet.fods"])
def test_workbooks(name):
    ext = os.path.splitext(name)[1]
    data = FILES.read(name)
    assert values(data, ext) == SHEET
    b = Workbook(name)
    b.load(data, ext)
    s = b.sheets[0]
    assert s.cells[4, 3].v == "=SUM(D2:D4)" and s.cells[0, 0].style.bold and s.cells[1, 2].style.fmt == "0.00"
    s.cells[1, 1] = s.cells[1, 1]._replace(v=4)
    b.changed()
    assert b.value(4, 3) == 322.5


def test_database_from_old_excel():
    d = Cards("x.xls")
    d.load(FILES.read("sheet.xls"), ".xls")
    assert [f.name for f in d.fields][:2] == ["Товар", "Кол-во"]


def test_web_tables():
    rows = values(FILES.read("sheet.html"), ".xls")
    assert rows[:5] == SHEET[:5]
    page = b"""<table><caption>First</caption><tr><th colspan=2>Head</th></tr><tr><td style='mso-number-format:"\\@"'>007</td><td x:num="1.5">1,5</td></tr></table>
      <h2>Second</h2><table><tr><td>a<br>b</td><td>10%</td></tr></table>"""
    b = Workbook("x.xls")
    b.load(page, ".xls")
    first, second = b.sheets
    assert (first.name, second.name) == ("First", "Second") and first.merges == ((0, 0, 0, 1),)
    assert first.cells[1, 0].v == "007" and first.cells[1, 1].v == 1.5 and second.cells[0, 0].v == "a\nb" and second.cells[0, 1].v == .1


def test_parts_of_a_second():
    from dornix_office import numfmt
    assert [numfmt.show(3.14159, f)[0] for f in ("[h]:m:s.000", "[s].000", "[ss]")] == ["75:23:53.376", "271433.376", "271433"]


def test_sylk_and_dif():
    sylk = (b"ID;PWXL;N;E\r\nP;PGeneral\r\nP;P0.00\r\nC;Y1;X1;K\"Name; first\"\r\nC;X2;K2\r\nF;P1;FF2G;X3\r\nC;K6;ERC[-1]*3\r\n"
            b"C;Y2;X2;K5;ESUM(R1C2:R[-1]C[1])\r\nC;X3;KTRUE\r\nE\r\n").replace(b"; first", b";; first")
    assert values(sylk, ".slk") == [["Name; first", 2, 6], [None, 8, True]]
    dif = b'TABLE\r\n0,1\r\n"EXCEL"\r\nVECTORS\r\n0,2\r\n""\r\nTUPLES\r\n0,2\r\n""\r\nDATA\r\n0,0\r\n""\r\n-1,0\r\nBOT\r\n1,0\r\n"a ""b"""\r\n0,1.5\r\nV\r\n' \
          b'-1,0\r\nBOT\r\n0,1\r\nTRUE\r\n0,0\r\nNA\r\n-1,0\r\nEOD\r\n'
    rows = values(dif, ".dif")
    assert rows[0] == ['a "b"', 1.5] and rows[1][0] is True and str(rows[1][1]) == "#N/A"


@pytest.mark.parametrize("r1c1, a1", [("R[-1]C*2", "C4*2"), ("SUM(R1C1:R[2]C[-1])", "SUM($A$1:B7)"), ('"R1C1"&RC1', '"R1C1"&$A5'),
                                      ("'R1C1'!R1C1", "'R1C1'!$A$1"), ("SUM(C)+SUM(R2)", "SUM(C:C)+SUM($2:$2)"), ("ROUND(RC[1],0)", "ROUND(D5,0)")])
def test_r1c1(r1c1, a1):
    assert gridfiles.a1(r1c1, 4, 2) == a1


def test_xml_of_excel_2003():
    xml = """<?xml version="1.0"?><?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Styles>
<Style ss:ID="d"><NumberFormat ss:Format="Short Date"/><Font ss:Bold="1"/></Style></Styles><Worksheet ss:Name="One"><Table>
<Row ss:Index="2"><Cell><Data ss:Type="Number">4</Data></Cell><Cell ss:Index="3" ss:Formula="=RC[-2]*2"><Data ss:Type="Number">8</Data></Cell></Row>
<Row><Cell ss:StyleID="d" ss:MergeAcross="1"><Data ss:Type="DateTime">2026-12-25T00:00:00.000</Data></Cell></Row></Table></Worksheet></Workbook>"""
    for data in (xml.encode(), b"\xff\xfe" + xml.encode("utf-16-le")):
        b = Workbook("x.xls")
        b.load(data, ".xls")
        s = b.sheets[0]
        assert s.name == "One" and b.value(1, 2) == 8 and s.merges == ((2, 0, 2, 1),)
        assert s.cells[2, 0].v == 46381 and s.cells[2, 0].style.bold and s.cells[2, 0].style.fmt == "dd/mm/yyyy"


def xlsb():
    """The smallest binary workbook: 2, 3.5, "text" and =A1*B1."""
    def rec(op, body=b""):
        head = bytes([op]) if op < 128 else bytes([op & 0x7F | 0x80, op >> 7])
        return head + bytes([len(body)]) + body

    def text(t):
        return struct.pack("<I", len(t)) + t.encode("utf-16-le")

    def cell(c):
        return struct.pack("<II", c, 0)
    ref = lambda c: b"\x44" + struct.pack("<IH", 0, c | 0xC000)      # noqa: E731
    tokens = ref(0) + ref(1) + b"\x05"
    sheet = (rec(0, struct.pack("<III", 0, 0, 0x12C) + bytes(9)) + rec(2, cell(0) + struct.pack("<I", 2 << 2 | 2)) + rec(5, cell(1) + struct.pack("<d", 3.5)) +
             rec(7, cell(2) + struct.pack("<I", 0)) + rec(9, cell(3) + struct.pack("<dH", 7, 0) + struct.pack("<I", len(tokens)) + tokens + bytes(4)))
    rel = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="%s" Target="%s"/></Relationships>'
    office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
    return markup._zip({"[Content_Types].xml": "<Types/>", "_rels/.rels": rel % (office + "officeDocument", "xl/workbook.bin"),
                        "xl/workbook.bin": rec(156, struct.pack("<II", 0, 1) + text("rId1") + text("Лист")),
                        "xl/_rels/workbook.bin.rels": rel % (office + "worksheet", "worksheets/sheet1.bin"),
                        "xl/worksheets/sheet1.bin": sheet, "xl/sharedStrings.bin": rec(19, b"\0" + text("text"))})


def test_xlsb():
    b = Workbook("x.xlsb")
    b.load(xlsb(), ".xlsb")
    assert b.sheets[0].name == "Лист" and [b.value(0, c) for c in range(4)] == [2, 3.5, "text", 7]
    assert b.sheets[0].cells[0, 3].v == "=A1*B1"


def test_smart_tables_become_places():
    tables = {"sales": ("One", 1, 0, 4, 2, 1, 1, ["name", "price", "a [b]"])}
    for f, want in (("=SUM(Sales[Price])", "=SUM($B$3:$B$4)"), ("=Sales[[#This Row],[Price]]*2", "=$B4*2"), ("=SUM(Sales)", "=SUM($A$3:$C$4)"),
                    ("=Sales[[#Totals],[Price]]", "=$B$5"), ("=Sales[[#Headers],[Name]:[Price]]", "=$A$2:$B$2"), ("=Sales[Nothing]", "=#REF!"),
                    ('="Sales[Price]"', '="Sales[Price]"'), ("=SUM(Sales[a '[b']])", "=SUM($C$3:$C$4)"), ("=Sales!A1", "=Sales!A1")):
        assert sheetio._plain_tables(f, tables, "One", 3) == want
    assert sheetio._plain_tables("=SUM(Sales[Price])", tables, "Two", 3) == "=SUM(One!$B$3:$B$4)"


def test_answers_of_the_file_where_we_cannot_calculate():
    openpyxl = pytest.importorskip("openpyxl")
    wb = openpyxl.Workbook()
    wb.active["A1"] = "=OTHERPROGRAM(1)"
    wb.active["A2"] = "=A1+1"
    out = io.BytesIO()
    wb.save(out)
    data = sheetio._with_values(out.getvalue(), {1: {"A1": 41, "A2": 42}})
    assert values(data, ".xlsx") == [[41], [42]]


def test_thousands_of_joined_cells():
    openpyxl = pytest.importorskip("openpyxl")
    wb = openpyxl.Workbook()
    out = io.BytesIO()
    wb.active["A1"] = 5
    wb.save(out)
    z = zipfile.ZipFile(io.BytesIO(out.getvalue()))
    parts = {n: z.read(n) for n in z.namelist()}
    joined = "".join('<mergeCell ref="A%d:B%d"/>' % (i, i) for i in range(1, 20001))
    parts["xl/worksheets/sheet1.xml"] = parts["xl/worksheets/sheet1.xml"].replace(b"</sheetData>", ("</sheetData><mergeCells>%s</mergeCells>" % joined).encode())
    b = Workbook("x.xlsx")
    b.load(markup._zip(parts), ".xlsx")
    assert len(b.sheets[0].merges) == 20000 and b.sheets[0].merges[0] == (0, 0, 0, 1)


# ================================================================ slides
@pytest.mark.parametrize("name", ["deck.ppt", "deck.odp"])
def test_presentations(name):
    d = deck.Deck(name)
    d.load(FILES.read(name), os.path.splitext(name)[1])
    first, second, third = d.slides
    assert first.title == "Проект" and first.cover and "Подзаголовок" in first.body
    assert second.title == "Пункты" and second.body == "- один\n- два\n   - глубже\n\nПросто текст" and second.notes == "Заметка"
    assert third.title == "Таблица" and "| 1   | 2   |" in third.body


# ================================================================ passwords and mistakes
@pytest.mark.parametrize("name", ["enc.doc", "enc.docx", "enc.odt", "enc.xls", "enc.xlsx", "enc.ods", "enc.odp"])
def test_passwords(name):
    data, ext = FILES.read(name), os.path.splitext(name)[1]
    assert formats.is_locked(data) and not formats.is_locked(FILES.read("text.doc"))
    assert formats.unlock(data, "wrong") is None
    with pytest.raises(formats.Locked):
        formats.open_up(data, ext)
    plain = formats.unlock(data, "тайна1")
    if name.startswith("enc.x") or ext == ".ods":
        assert values(plain, ext) == SHEET
    elif ext == ".odp":
        assert formats.read_slides(plain, ext)[0][0].title == "Проект"
    else:
        assert shown(plain, ext) == TEXT


def test_wrong_program_and_unknown_files():
    with pytest.raises(FormatError, match="Sheets"):
        formats.read_document(FILES.read("sheet.xls"), ".doc")
    with pytest.raises(FormatError, match="Text"):
        formats.load_workbook(FILES.read("text.doc"), ".xls", Workbook())
    with pytest.raises(FormatError, match="LibreOffice"):
        formats.read_document(b"\0\1\2\3" * 50, ".wpd")


def test_every_file_finds_its_program(tmp_path):
    def about(name, data):
        (tmp_path / name).write_bytes(data)
        return formats.about(str(tmp_path / name))
    assert about("a.doc", FILES.read("text.doc")) == ("writer", True)
    assert about("b.doc", FILES.read("sheet.xls")) == ("sheets", False)
    assert about("c", FILES.read("deck.ppt")) == ("slides", False)
    assert about("d.xml", FILES.read("text.xml")) == ("writer", True)
    assert about("e.xml", b"<?xml version='1.0'?><a/>") == (None, False)
    assert about("f.dot", b"digraph { a -> b }") == (None, False)
    assert about("g.key", b"-----BEGIN PRIVATE KEY-----") == (None, False)
    assert about("h.doc", b"just a text") == (None, False)
    assert about("i.pdf", FILES.read("text.pdf")) == ("writer", True)
    assert about("j.py", b"print()") == (None, False)
    assert formats.about(str(tmp_path / "new.xlsx"))[0] == "sheets"


@pytest.mark.parametrize("name", ["text.doc", "text.rtf", "text.pdf", "sheet.xls", "deck.ppt", "text.xml", "enc.docx"])
def test_damaged_files_are_refused_politely(name):
    data, ext = FILES.read(name), os.path.splitext(name)[1]
    read = {"t": lambda d: formats.read_document(d, ext), "e": lambda d: formats.read_document(d, ext),
            "s": lambda d: Workbook("x").load(d, ext), "d": lambda d: deck.Deck().load(d, ext)}[name[0]]
    for part in range(1, 24):
        n = len(data) * part // 24
        for broken in (data[:n], data[:n] + b"\xff" * 64 + data[n + 64:]):
            try:
                read(broken)
            except (FormatError, ValueError, IndexError, KeyError, struct.error, TypeError, AttributeError, UnicodeError, OverflowError):
                pass            # FileDoc.open() and DocBuffer make a FormatError of these


def test_conversion():
    assert converter.convert(FILES.read("text.doc"), ".doc", ".md").decode().strip() == TEXT
    assert converter.convert(FILES.read("sheet.xls"), ".xls", ".csv").decode("utf-8-sig").splitlines()[1] == "Яблоки,3,12.5,37.5"
    assert converter.convert(FILES.read("deck.ppt"), ".ppt", ".md").decode().startswith("# Проект")
    assert shown(converter.convert(FILES.read("text.doc"), ".doc", ".rtf"), ".rtf") == TEXT
