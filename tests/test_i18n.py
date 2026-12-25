"""Every text of the office has a translation, and every menu can be used with letters."""

import ast
import re
from pathlib import Path

import pytest

from ded import i18n
from ded.ui import parse_hot
from dornix_office import tr
from dornix_office.functions import FUNCS

HERE = Path(tr.__file__).parent
MARKS = re.compile(r"%(?:\.\d)?[sd%]|\{\{|\\n")


@pytest.fixture(autouse=True)
def tables():
    tr.install()
    yield
    i18n.set_language("en")


def texts():
    out = {}
    for f in sorted(HERE.glob("*.py")):
        for n in ast.walk(ast.parse(f.read_text(encoding="utf-8"))):
            if isinstance(n, ast.Call) and isinstance(n.func, ast.Name) and n.func.id in ("_", "N_") and n.args \
                    and isinstance(n.args[0], ast.Constant):
                out[n.args[0].value] = f.name
    for f in FUNCS.values():
        for a in f.args.split(","):
            word = a.strip("[] ")
            if word and word != "...":
                out[word.replace("_", " ")] = "functions.py"
    return out


@pytest.mark.parametrize("lang", ["ru", "fr"])
def test_everything_is_translated(lang):
    table = i18n._TABLES[lang]
    assert [t for t in texts() if t not in table] == []


def test_rows_are_used_and_unique():
    used, names = texts(), [r[0] for r in tr.ROWS]
    assert [n for n in names if n not in used] == []
    assert sorted({n for n in names if names.count(n) > 1}) == []


def test_placeholders_and_hot_letters():
    for en, ru, fr in tr.ROWS:
        for t in (ru, fr):
            assert sorted(MARKS.findall(t)) == sorted(MARKS.findall(en)), en
            assert (parse_hot(en)[1] >= 0) == (parse_hot(t)[1] >= 0), en


@pytest.mark.parametrize("lang", ["en", "ru", "fr"])
def test_letters_of_menus(lang):
    from dornix_office.calendars import Calendar
    from dornix_office.contacts import Contacts
    from dornix_office.database import Database
    from dornix_office.sheets import Sheets
    from dornix_office.shell import Home
    from dornix_office.slides import Slides
    from dornix_office.writer import Writer
    i18n.set_language(lang)
    wrong = []
    for cls in (Home, Sheets, Database, Slides, Calendar, Contacts):
        app = cls.__new__(cls)
        app.docs = []
        menus = [("≡", app.office_menu())] + list(app.all_menus())
        groups = [("", [t for t, _i in menus[1:]])] + [(t, [i[0] for i in items if i]) for t, items in menus]
        for title, labels in groups:
            seen = {}
            for lb in labels:
                text, at = parse_hot(lb)
                if at >= 0:
                    ch = text[at].lower()
                    if ch in seen:
                        wrong.append("%s %s: %s / %s" % (cls.NAME, parse_hot(title)[0], seen[ch], lb))
                    seen[ch] = lb
    app = Writer.__new__(Writer)
    from ded.app import App
    before = {t: [i for i in items if i] for t, items in App._all_menus(app)}
    for title, items in app._all_menus()[1:]:
        taken = {parse_hot(i[0])[0][parse_hot(i[0])[1]].lower() for i in before[title]}
        for i in items:
            if i and i not in before[title]:
                text, at = parse_hot(i[0])
                if text[at].lower() in taken:
                    wrong.append("writer %s: %s, free are %s" % (title, i[0], [c for c in text.lower() if c not in taken]))
                taken.add(text[at].lower())
    assert wrong == []
