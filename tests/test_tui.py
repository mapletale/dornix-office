"""The office as a person sees it: a real process in a pseudo-terminal."""

import json
import os
import signal
import time

import pytest

from term import Term

from dornix_office import contacts, deck
from dornix_office.cards import Cards
from dornix_office.sheet import Workbook


def load(cls, path):
    d = cls()
    d.open(str(path))
    return d


def test_home_and_programs(tmp_path):
    with Term(tmp_path) as t:
        t.has("Programs", "Text", "Sheets", "Database", "Slides", "Calendar", "Contacts", "Templates", "Recent files")
        t.keys("F4").has("Sheet1", "Sheets")
        t.keys("5", "Enter", "M-q").has("Programs")
        t.keys("F6").has("Notes for the speaker")
        t.keys("C-F6").wait_for("Programs")          # the ring: slides are the last, then home
        t.keys("C-F6").has("Sheet1")
        t.keys("M-q", "M-x").has("Save changes")      # what was typed is not lost without a question
        t.keys("n")
        assert t.wait_exit() == 0


def test_spreadsheet(tmp_path):
    with Term(tmp_path, "sheets") as t:
        t.keys("1", "0", "Enter", "2", "0", "Enter", "F9", "Enter").has("30")
        t.keys("Up", "F4").has("=SUM(A1:A2)")
        t.keys("Esc", "Right", "=", "Left", "*", "2", "Enter").has("60")
        t.keys("C-z").lacks("60")
        t.keys("C-y").has("60")
        t.keys("F2", "a", "Enter").wait_for("Saved: a.xlsx")
    b = load(Workbook, tmp_path / "a.xlsx")
    assert b.sheet.cells[2, 0].v == "=SUM(A1:A2)" and b.value(2, 1) == 60


def test_function_name_and_chart(tmp_path):
    (tmp_path / "s.csv").write_text("Month,Sum\nJan,10\nFeb,20\nMar,5\n")
    with Term(tmp_path, "s.csv", cols=100) as t:
        t.keys("Right", "Down", "S-F9", "Enter", "Enter").settle(0.3)
        t.has("Jan", "Feb", "Mar").keys("Esc").wait_for("Esc - back").keys("Esc").wait_for("10Menu")
        t.keys("C-End", "Down", "=", "A", "V", "E").wait_for("AVERAGE").keys("Tab").has("Functions")
        t.keys("Down", "Enter").has("=AVERAGE(")


def test_russian_office(tmp_path):
    with Term(tmp_path, "sheets", lang="ru") as t:
        t.keys("2", "Enter", "3", "Enter", *"=СУММ(A1:A2)*1,5", "Enter").has("7,5", "Лист1", "Таблицы")
        t.keys("M-ф").has("Сохранить как")
        t.keys("Esc", "Esc", "M-q").has("Программы", "База данных")


def test_database(tmp_path):
    with Term(tmp_path, "base") as t:
        t.has("New database").keys("Down", "Down", "Enter").has("Author")
        t.keys("Ins", *"Dune", "Tab", *"Herbert", "Tab", *"1965", "Enter")
        t.keys("Ins", *"Emma", "Tab", *"Austen", "Enter").has("Dune", "Herbert", "Emma")
        t.keys("F4").has("Author", "Austen").keys("F4")
        t.keys("F2", "b", "Enter").wait_for("Saved: Libraryb.dxdb")
    d = load(Cards, tmp_path / "Libraryb.dxdb")
    assert [r[0] for r in d.records.values()] == ["Dune", "Emma"] and list(d.records.values())[0][2] == 1965


def test_slides_and_show(tmp_path):
    with Term(tmp_path, "slides", cols=100) as t:
        t.keys(*"Hello", "Enter", *"- one", "Enter", *"two", "F9", *"Second", "Enter", *"text")
        t.has("1■Hello", "2 Second", "Slide 2 of 2")
        t.keys("S-F5").has("Hello", "• one", "• two", "1/2")
        t.keys("Right").has("Second", "2/2")
        t.keys("Right").has("End of the show")
        t.keys("Esc").has("Slide 2 of 2")
        t.keys("F2", "c", "Enter").wait_for("Saved: c.pptx")
    d = load(deck.Deck, tmp_path / "c.pptx")
    assert deck.to_markdown(d.slides) == "# Hello\n\n- one\n- two\n\n---\n\n## Second\n\ntext"


def test_undo_joins_typing(tmp_path):
    with Term(tmp_path, "slides") as t:
        t.keys(*"Hello").has("Hello").keys("C-z").lacks("Hello").keys("C-y").has("Hello")


def test_calendar_keeps_itself(tmp_path):
    with Term(tmp_path, "calendar") as t:
        t.keys(*"14:30 Dentist", "Enter").has("14:30 Dentist")
        t.keys("5").settle(0.5)                      # "5" can also begin the time of an event
        t.keys("F6", *"Buy milk", "F2").has("Buy milk")
        t.keys("Space").has("[x] Buy milk")
        t.keys("M-q").has("14:30  Dentist")           # today on the home screen
    text = (tmp_path / "data" / "dornix-office" / "calendar.ics").read_text(encoding="utf-8")
    assert "SUMMARY:Dentist" in text and "BEGIN:VTODO" in text


def test_contacts_and_letter(tmp_path):
    with Term(tmp_path, "contacts") as t:
        t.keys("F9", *"Smith", "Tab", *"John", "F2").has("Smith")
        t.keys("F6").wait_for("Dear John").keys("M-q")
    b = load(contacts.Book, tmp_path / "data" / "dornix-office" / "contacts.vcf")
    assert len(b.people if hasattr(b, "people") else b.items) == 1


def test_templates(tmp_path):
    with Term(tmp_path, rows=30) as t:
        t.keys("F9").has("New from a template").keys(*"loan", "Enter").wait_for("33,214.31")
        t.keys("M-q", "F9", *"resume", "Enter").wait_for("# Name Surname")


def test_docx_is_edited_as_text(tmp_path):
    from dornix_office import markup
    (tmp_path / "d.docx").write_bytes(markup.to_docx(markup.parse("# Head\n\nSome **bold** text")))
    with Term(tmp_path, "d.docx") as t:
        t.wait_for("Some **bold** text").keys("C-End", *" more", "F2").wait_for("Saved")
    assert markup.show(markup.read_document((tmp_path / "d.docx").read_bytes())[0]) == "# Head\n\nSome **bold** text more"


def test_letters_from_a_table(tmp_path):
    (tmp_path / "p.csv").write_text("Name,City\nAnn,Paris\nBob,Rome\n")
    (tmp_path / "l.md").write_text("Dear {{Name}} from {{City}}!\n")
    with Term(tmp_path, "l.md", rows=30) as t:
        t.keys("M-t", "g").wait_for("Where are the names").keys("Down", "Down", "Enter", *"p.csv", "Enter").wait_for("Letters: 2")
        t.keys("Enter").wait_for("Dear Ann from Paris!").has("Dear Bob from Rome!", "\\newpage")


def test_every_file_opens_in_its_program(tmp_path):
    d = Cards()
    (tmp_path / "a.dxdb").write_bytes(d.dump(".dxdb"))
    (tmp_path / "b.csv").write_text("Name,City\nAnn,Paris\n")
    with Term(tmp_path, "a.dxdb", "b.csv") as t:
        t.wait_for("Paris").has("Sheets", "Sheet1").lacks("Database")
    with Term(tmp_path, "base", "b.csv") as t:
        t.wait_for("Paris").has("Database")


def test_export_from_the_editor(tmp_path):
    (tmp_path / "l.md").write_text("# Head\n\ntext\n")
    with Term(tmp_path, "l.md") as t:
        t.keys("F10").settle(0.3)
        menu = t.text()
        at = next(i for i, l in enumerate(x for x in menu.split("\n")[2:] if "├" not in x) if "Export with headings" in l)
        t.keys(*["Down"] * at, "Enter").wait_for("l.docx").keys("Enter").wait_for("Exported:")
    assert (tmp_path / "l.docx").read_bytes()[:2] == b"PK"


@pytest.mark.parametrize("program, keys, seen", [
    ("sheets", ("7", "7", "7", "Enter"), "777"), ("base", ("Enter", "Ins", *"Kept", "Enter"), "Kept"), ("slides", (*"Kept", "Enter"), "Kept")])
def test_work_survives_a_crash(tmp_path, program, keys, seen):
    with Term(tmp_path, program) as t:
        t.keys(*keys)
        folder = tmp_path / "state" / "dornix-office" / "autosave"
        end = time.time() + 25
        while time.time() < end and not list(folder.glob("*.txt")):
            t.pump(0.3)
        t.kill()
    with Term(tmp_path) as t:
        t.wait_for("Unsaved documents were found").settle(0.5)      # keys typed too soon are not an answer
        t.keys("Enter").wait_for(seen)


def test_hangup_keeps_work(tmp_path):
    with Term(tmp_path, "sheets") as t:
        t.keys("8", "8", "8", "Enter")
        t.kill(signal.SIGHUP)
    with Term(tmp_path) as t:
        t.wait_for("Unsaved documents were found").settle(0.5)
        t.keys("Enter").wait_for("888")


def test_password(tmp_path):
    crypt = pytest.importorskip("ded.crypt")
    if not crypt.available():
        pytest.skip("no cryptography")
    with Term(tmp_path, "sheets") as t:
        t.keys(*"secret", "Enter", "M-f", "y").wait_for("assword")
        t.keys(*"horse battery", "Tab", *"horse battery", "Enter").settle(0.5)
        t.keys("F2")
        if "Save as" in t.text():
            t.keys("p", "Enter")
        t.wait_for("Saved with a password", 60)
        name = [n for n in os.listdir(str(tmp_path)) if n.startswith("p")][0]
        data = (tmp_path / name).read_bytes()
        assert crypt.is_encrypted(data) and b"secret" not in data
    with Term(tmp_path, name) as t:
        t.wait_for("assword").keys(*"horse battery", "Enter").wait_for("secret", 60)


def test_changed_outside(tmp_path):
    f = tmp_path / "o.csv"
    f.write_text("a,b\n1,2\n")
    with Term(tmp_path, "o.csv") as t:
        t.has("1")
        time.sleep(1.1)
        f.write_text("a,b\n77,2\n")
        t.wait_for("77")


@pytest.mark.parametrize("rows, cols, term", [(8, 30, "xterm-256color"), (24, 80, "xterm"), (24, 80, "vt100"), (50, 200, "xterm-256color")])
def test_windows_and_terminals(tmp_path, rows, cols, term):
    with Term(tmp_path, rows=rows, cols=cols, term=term) as t:
        for key in ("F4", "F5", "F6", "F7", "F8"):
            t.keys(key, "Esc", "a", "Down", "Esc", "F10", "Right", "Esc", "Esc", "M-q")
            assert t.exited is None, t.text()
        assert "Error" not in t.text()


def test_convert_from_the_command_line(tmp_path):
    (tmp_path / "a.csv").write_text("x,y\n1,2\n")
    with Term(tmp_path, "a.csv", "-c", "a.xlsx") as t:
        assert t.wait_exit() == 0
        t.has("Written: a.xlsx")
    assert load(Workbook, tmp_path / "a.xlsx").value(1, 1) == 2


def test_settings_are_shared_with_ded(tmp_path):
    with Term(tmp_path, cfg={"theme": "light", "fkey_bar": False}) as t:
        t.lacks("10Menu")
    assert json.loads((tmp_path / "cfg" / "ded" / "config.json").read_text())["theme"] == "light"


def test_old_word_file(tmp_path):
    from test_formats import FILES, TEXT

    from dornix_office import markup
    (tmp_path / "old.doc").write_bytes(FILES.read("text.doc"))
    with Term(tmp_path, "old.doc") as t:
        t.wait_for("**жирный**").keys("C-End", *" more", "F2").wait_for("only be opened, not saved").keys("Enter")
        t.wait_for("old.docx").keys("Enter").wait_for("Saved: old.docx")
    assert (tmp_path / "old.doc").read_bytes() == FILES.read("text.doc")
    assert markup.show(markup.read_document((tmp_path / "old.docx").read_bytes())[0]).strip() == TEXT + " more"


def test_password_of_excel(tmp_path):
    from test_formats import FILES
    (tmp_path / "a.xlsx").write_bytes(FILES.read("enc.xlsx"))
    with Term(tmp_path, "a.xlsx") as t:
        t.wait_for("is protected by a password").keys(*"no", "Enter").wait_for("Wrong password").keys(*"тайна1", "Enter")
        t.wait_for("Яблоки").keys(*"5", "Enter", "F2").wait_for("the password of the file")


def test_old_excel_and_powerpoint(tmp_path):
    from test_formats import FILES
    (tmp_path / "a.xls").write_bytes(FILES.read("sheet.xls"))
    (tmp_path / "b.ppt").write_bytes(FILES.read("deck.ppt"))
    with Term(tmp_path, "a.xls") as t:
        t.wait_for("Яблоки").wait_for("310").keys("F2").wait_for("only be opened, not saved").keys("Enter").wait_for("a.xlsx")
        t.keys("Enter").wait_for("Saved: a.xlsx")
    with Term(tmp_path, "b.ppt") as t:
        t.wait_for("Пункты").wait_for("Подзаголовок")


def test_tiles_of_the_home_screen(tmp_path):
    with Term(tmp_path) as t:
        t.has("Dornix Editor (DED)", "Database", "Book reader", "F9", "FB2, EPUB")
        t.keys("Right", "Down").has("Meetings, birthdays")
        t.keys("Down", "Left", "Up", "Up").has("Letters, notes")
        y = next(i for i in range(24) if "Contacts" in t.line(i))
        t.click(y + 1, t.line(y).index("Contacts")).has("The address book is empty")
        t.keys("F11").has("Programs")
        (tmp_path / "a.csv").write_text("x,y\n1,2\n")
        t.keys("F3", *"a.csv").keys("Enter").has("Opened: a.csv").keys("F11")
        t.keys("Tab").has("Enter - open   Del - remove").keys("Up").lacks("Del - remove")
        t.keys("Tab", "Enter").has("A1")


@pytest.mark.parametrize("rows, cols", [(24, 79), (18, 100), (12, 60), (10, 40), (40, 160)])
def test_home_screen_of_any_size(tmp_path, rows, cols):
    with Term(tmp_path, rows=rows, cols=cols, lang="ru") as t:
        t.has("Программы", "Dornix Editor (DED)")
        t.keys(*["Down"] * 5)
        t.keys("Enter", "F11").has("Программы")


def test_markdown_as_slides(tmp_path):
    (tmp_path / "d.md").write_text("# One\n\n- a\n\n---\n\n# Two\n")
    with Term(tmp_path, "slides", "d.md") as t:
        t.has("Slide 1 of 2")
    with Term(tmp_path, "d.md") as t:
        t.has("DED", "# One")


def test_keys_of_documents_do_nothing_at_home(tmp_path):
    with Term(tmp_path) as t:
        t.keys("C-z", "C-y", "S-F2").has("Programs").lacks("Error")
        t.keys("F2").wait_for("Untitled")
        t.keys("F11").wait_for("Programs").lacks("Error")
