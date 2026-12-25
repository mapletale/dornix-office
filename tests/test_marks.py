"""The marked cell is exactly the cell: what is highlighted is compared with the lines between columns."""

import random

import openpyxl
import pytest
from openpyxl.styles import PatternFill

from term import Term

# background of the cell with the cursor (role list_sel) as pyte names it
MARK = {"modern": "0087af", "lexicon": "black", "light": "005faf", "terminal": "blue"}
SEL = {"modern": "005f87", "lexicon": "cyan", "light": "afd7ff", "terminal": "white"}


def marked(t, y, color, x1=0):
    """[first, after the last] column of the line with this background."""
    row = t.screen.buffer[y]
    at = [x for x in range(x1, t.cols) if row[x].bg == color]
    assert at, "nothing is marked in line %d:\n%s" % (y, t.text())
    assert at == list(range(at[0], at[-1] + 1)), "the mark has holes: %r\n%s" % (at, t.text())
    return at[0], at[-1] + 1


def columns(t, y, first):
    """[(first, after the last)] of the columns by the lines in the heading."""
    out, x = [], first
    for i in range(first, t.cols):
        if t.screen.buffer[y][i].data == "│":
            out.append((x, i))
            x = i + 1
    return out


def book(path):
    rnd = random.Random(7)
    wb = openpyxl.Workbook()
    ws = wb.active
    kinds = ["ab", "Юг", "a text that is longer than its cell", 12, 1234567.891, 123456789012345678, True, None, None,
             "日本語の長いテキストです", "é" * 9, "=1/0", "=SUM(1,2)"]
    for r in range(1, 16):
        for c in range(1, 12):
            v = rnd.choice(kinds)
            if v is not None:
                ws.cell(r, c, v)
            if rnd.random() < .2:
                ws.cell(r, c).fill = PatternFill("solid", fgColor="FFFF00")
    for c, w in zip("ABCDEFG", (9, 4, 14, 6, 21, 11, 3)):
        ws.column_dimensions[c].width = w
    wb.save(str(path))


@pytest.mark.parametrize("theme", sorted(MARK))
def test_cell_of_a_sheet(tmp_path, theme):
    book(tmp_path / "b.xlsx")
    with Term(tmp_path, "b.xlsx", cfg={"theme": theme}, cols=97) as t:
        t.wait_for("│ B")
        cols = columns(t, 2, 7)
        assert len(cols) >= 7
        gutter = cols[0][0]
        for r in range(12):
            for i in range(6):
                a, b = marked(t, 3 + r, MARK[theme], gutter)
                if t.screen.buffer[3 + r][b - 1].data == "" and b == cols[i][1] + 1:
                    b -= 1          # a wide character of a long text cannot be cut in halves by the line
                assert (a, b) == cols[i], (r, i)
                assert t.screen.buffer[2][cols[i][0]].bg != t.screen.buffer[2][cols[i + 1][0]].bg
                t.keys("Right")
            t.keys("Down", *["Left"] * 6)


@pytest.mark.parametrize("theme", sorted(MARK))
def test_block_of_cells(tmp_path, theme):
    with Term(tmp_path, "sheets", cfg={"theme": theme}) as t:
        cols = columns(t, 2, 6)
        t.keys("Right", "Down", "S-Right", "S-Right", "S-Down")
        first = cols[0][0]
        row = [t.screen.buffer[4][x].bg for x in range(t.cols)]
        assert {row[x] for x in range(cols[1][0], cols[3][1])} == {SEL[theme]}
        assert SEL[theme] not in row[first:cols[1][0]] + row[cols[3][1]:]
        assert marked(t, 5, MARK[theme], first) == cols[3]


@pytest.mark.parametrize("theme", sorted(MARK))
def test_click_marks_the_cell_under_the_mouse(tmp_path, theme):
    with Term(tmp_path, "sheets", cfg={"theme": theme}, cols=100) as t:
        cols = columns(t, 2, 6)
        for i in (3, 0, 5, 2):
            for x in (cols[i][0], cols[i][1] - 1):
                t.click(6, x)
                assert marked(t, 6, MARK[theme], cols[0][0]) == cols[i]
                t.click(9, cols[1][0])


@pytest.mark.parametrize("theme", sorted(MARK))
def test_cell_of_a_database(tmp_path, theme):
    (tmp_path / "p.csv").write_text("Name,City,Age,Note\nAnna,Paris,31,first\nБорис,Москва,40,длинный текст\n日本,Tokyo,5,x\n",
                                    encoding="utf-8")
    with Term(tmp_path, "base", "p.csv", cfg={"theme": theme}) as t:
        t.wait_for("Anna")
        head = next(y for y in range(24) if "City" in t.line(y))
        cols = columns(t, head, 4)
        for r in range(3):
            for i in range(len(cols)):
                assert marked(t, head + 1 + r, MARK[theme], cols[0][0]) == cols[i], (r, i)
                t.keys("Right")
            t.keys("Down", *["Left"] * 4)
