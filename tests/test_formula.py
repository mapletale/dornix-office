"""Formulas: the answers are those of Excel."""

import datetime

import pytest

from ded import i18n
from dornix_office import numfmt
from dornix_office.formula import FormulaError, XlError
from dornix_office.sheet import Workbook


def book(*rows):
    b = Workbook()
    with b.edit():
        for r, row in enumerate(rows):
            for c, t in enumerate(row):
                if t != "":
                    b.type_in(b.sheet, r, c, str(t))
    return b


def calc(text, *rows):
    b = book(*rows)
    with b.edit():
        b.type_in(b.sheet, 50, 0, text)
    v = b.value(50, 0)
    return v.code if isinstance(v, XlError) else v


TABLE = [("Name", "Dept", "Sum"), ("Ann", "A", 10), ("Bob", "B", 20), ("Eve", "A", 30), ("Zoe", "B", 5)]


@pytest.mark.parametrize("text, answer", [
    ("=1+2*3", 7), ("=2^3^2", 64), ("=-2^2", 4), ("=10%", 0.1), ("=7/2", 3.5), ("=1/0", "#DIV/0!"), ('="a"&1', "a1"),
    ('="a"="A"', True), ("=SUM(C2:C5)", 65), ("=AVERAGE(C2:C5)", 16.25), ("=MAX(C:C)-MIN(C:C)", 25), ("=COUNTA(A1:A9)", 5),
    ('=SUMIF(B2:B5,"A",C2:C5)', 40), ('=COUNTIF(C2:C5,">=10")', 3), ('=SUMIFS(C2:C5,B2:B5,"B",C2:C5,">5")', 20),
    ('=VLOOKUP("Eve",A2:C5,3,FALSE)', 30), ('=INDEX(C2:C5,MATCH("Bob",A2:A5,0))', 20), ('=XLOOKUP("Zoe",A2:A5,C2:C5)', 5),
    ('=VLOOKUP("Kim",A2:C5,3,FALSE)', "#N/A"), ('=IFERROR(VLOOKUP("Kim",A2:C5,3,FALSE),"none")', "none"),
    ('=IF(C2>5,"yes","no")', "yes"), ("=SUMPRODUCT((B2:B5=\"A\")*C2:C5)", 40), ('=TEXTJOIN("-",TRUE,A2:A5)', "Ann-Bob-Eve-Zoe"),
    ("=ROUND(2.345,2)", 2.35), ("=MOD(-3,2)", 1), ('=LEFT("Dornix",3)&LEN("Dornix")', "Dor6"), ('=UPPER("aя")', "AЯ"),
    ("=YEAR(DATE(2026,12,25))", 2026), ("=WEEKDAY(DATE(2026,12,25),2)", 5), ("=EDATE(DATE(2026,1,31),1)-DATE(2026,2,28)", 0),
    ("=NETWORKDAYS(DATE(2026,12,1),DATE(2026,12,31))", 23), ("=nosuch(1)", "#NAME?"), ("=C2+A2", "#VALUE!"),
])
def test_answers(text, answer):
    v = calc(text, *TABLE)
    assert v == pytest.approx(answer) if isinstance(answer, float) else v == answer


def test_loan():
    assert calc("=PMT(0.01,12,-1000)") == pytest.approx(88.8487887)
    assert calc("=NPV(0.1,100,100)") == pytest.approx(173.553719)


def test_circle_and_change():
    b = book(("=B1+1", "=A1"))
    assert isinstance(b.value(0, 0), XlError)
    b = book((2, "=A1*2"))
    assert b.value(0, 1) == 4
    with b.edit():
        b.type_in(b.sheet, 0, 0, "5")
    assert b.value(0, 1) == 10
    assert b.undo() and b.value(0, 1) == 4
    assert b.redo() and b.value(0, 1) == 10


def test_mistakes_are_shown():
    with pytest.raises(FormulaError):
        calc("=(1+2))")
    with pytest.raises(FormulaError):
        calc("=1+*2")


def test_rows_move_formulas():
    b = book((1, ""), (2, ""), ("=SUM(A1:A2)", "=A2"))
    with b.edit():
        b.insert(b.sheet, True, 1, 1)
    assert b.sheet.cells[3, 0].v == "=SUM(A1:A3)" and b.sheet.cells[3, 1].v == "=A3"
    with b.edit():
        b.insert(b.sheet, True, 0, -1)
    assert b.sheet.cells[2, 0].v == "=SUM(A1:A2)"


def test_fill_keeps_dollars():
    b = book((1, 5, "=A1*$B$1"), (2,), (3,))
    with b.edit():
        b.fill(b.sheet, (0, 2, 2, 2))
    assert [b.sheet.cells[r, 2].v for r in range(3)] == ["=A1*$B$1", "=A2*$B$1", "=A3*$B$1"]
    assert b.value(2, 2) == 15


def test_sheets_and_names():
    b = book((7,))
    with b.edit():
        b.add_sheet("My data")
        b.type_in(b.sheet, 0, 0, "=Sheet1!A1*2")
        b.set_name("rate", "=Sheet1!$A$1")
        b.type_in(b.sheet, 1, 0, "=rate+1")
    assert b.value(0, 0) == 14 and b.value(1, 0) == 8
    with b.edit():
        b.rename(b.sheets[0], "First one")
    assert b.sheet.cells[0, 0].v == "='First one'!A1*2" and b.value(0, 0) == 14


def test_russian_input():
    i18n.set_language("ru")
    numfmt.set_decimal(",") if hasattr(numfmt, "set_decimal") else None
    b = Workbook()
    assert b.read_formula('=СУММ(A1:A2;1,5)') == "=SUM(A1:A2,1.5)"
    assert b.read_formula('=ЕСЛИ(A1>1;"да";"нет")') == '=IF(A1>1,"да","нет")'


def test_what_is_typed():
    assert numfmt.parse_input("12%")[0] == pytest.approx(0.12)
    v, fmt = numfmt.parse_input("2026-12-25")
    assert v == numfmt.to_serial(datetime.date(2026, 12, 25)) and numfmt.is_date_code(fmt)
    assert numfmt.parse_input("007 agent")[0] == "007 agent"


def test_sort_and_pivot_source():
    b = book(*TABLE)
    with b.edit():
        b.sort(b.sheet, (0, 0, 4, 2), [(2, True)], True)
    assert [b.value(r, 0) for r in range(5)] == ["Name", "Eve", "Bob", "Ann", "Zoe"]
