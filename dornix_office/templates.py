"""Ready documents: letters, tables, presentations, databases.

The texts are in three languages right here, not in the translation table: a letter is written
differently in every country, it is not translated line by line.
"""

import calendar
import datetime

from ded.i18n import N_, _, get_language

from . import numfmt
from .dates import date_code, fmt_date
from .sheet import PLAIN, Cell


def say(en, ru, fr):
    return {"ru": ru, "fr": fr}.get(get_language(), en)


# ================================================================ texts
def letter():
    return say("""\
Your name
Your address

-> {today}

To: name
Company, address

**Subject of the letter**

Dear Sir or Madam,

Write here why you are writing.

Write here what you ask for and by what date.

Yours faithfully,

Your name
""", """\
-> Кому: должность, фамилия и инициалы
-> Название организации
-> от Фамилия Имя Отчество
-> адрес, телефон

-> **ПИСЬМО** <-

Уважаемый Имя Отчество!

Напишите здесь, по какому поводу вы обращаетесь.

Напишите здесь, о чём вы просите и к какому сроку.

С уважением,
Имя Фамилия

{today}
""", """\
Prénom Nom
Adresse

-> Nom du destinataire
-> Société, adresse

-> Le {today}

**Objet : objet de la lettre**

Madame, Monsieur,

Écrivez ici le motif de votre lettre.

Écrivez ici ce que vous demandez et pour quelle date.

Je vous prie d'agréer, Madame, Monsieur, mes salutations distinguées.

Prénom Nom
""")


def resume():
    return say("""\
# Name Surname

City · phone · email

## Goal

The position you want, in one line.

## Experience

**Company, position** (2022 to now)

- what you were responsible for
- a result with a number

**Company, position** (2018 to 2022)

- what you did

## Education

**University**, specialty, year

## Skills

- languages
- programs
""", """\
# Имя Фамилия

Город · телефон · почта

## Цель

Желаемая должность, одной строкой.

## Опыт работы

**Компания, должность** (с 2022 года по настоящее время)

- за что вы отвечали
- результат с цифрой

**Компания, должность** (2018 - 2022)

- что вы делали

## Образование

**Учебное заведение**, специальность, год

## Навыки

- языки
- программы
""", """\
# Prénom Nom

Ville · téléphone · courriel

## Objectif

Le poste recherché, en une ligne.

## Expérience

**Société, poste** (depuis 2022)

- vos responsabilités
- un résultat chiffré

**Société, poste** (2018 - 2022)

- ce que vous avez fait

## Formation

**Établissement**, spécialité, année

## Compétences

- langues
- logiciels
""")


def request():
    return say("""\
-> To: position, name
-> From: name, department

-> **REQUEST** <-

I ask for a leave of ___ days from {today}.

Date: {today}

Signature: ______________
""", """\
-> Директору
-> ООО «Название»
-> Фамилия И. О.
-> от Фамилия Имя Отчество

-> **ЗАЯВЛЕНИЕ** <-

Прошу предоставить мне ежегодный оплачиваемый отпуск с {today} на ___ календарных дней.

{today}

Подпись ______________ / Фамилия И. О. /
""", """\
-> À l'attention de : fonction, nom
-> De : nom, service

-> **DEMANDE** <-

Je sollicite un congé de ___ jours à compter du {today}.

Fait le {today}

Signature : ______________
""")


def minutes():
    return say("""\
# Minutes of the meeting

**Date:** {today}
**Present:** names

## Agenda

1. First question
2. Second question

## Decisions

| What | Who | By when |
|------|-----|---------|
|      |     |         |
|      |     |         |

Next meeting: date
""", """\
# Протокол совещания

**Дата:** {today}
**Присутствовали:** фамилии

## Повестка

1. Первый вопрос
2. Второй вопрос

## Решения

| Что сделать | Кто | К какому сроку |
|-------------|-----|----------------|
|             |     |                |
|             |     |                |

Следующее совещание: дата
""", """\
# Compte rendu de réunion

**Date :** {today}
**Présents :** noms

## Ordre du jour

1. Première question
2. Deuxième question

## Décisions

| Action | Responsable | Échéance |
|--------|-------------|----------|
|        |             |          |
|        |             |          |

Prochaine réunion : date
""")


def invitation():
    """A letter for the merge with a list."""
    return say("""\
-> {today}

Dear {{{{First name}}}} {{{{Last name}}}},

We invite you to our celebration on ____________ at ______.

Address: ____________________

Please let us know if you can come.

Yours, ____________
""", """\
-> {today}

{{{{Имя}}}} {{{{Фамилия}}}}, здравствуйте!

Приглашаем вас на праздник ____________ в ______.

Адрес: ____________________

Пожалуйста, сообщите, сможете ли вы прийти.

С уважением, ____________
""", """\
-> Le {today}

Bonjour {{{{Prénom}}}} {{{{Nom}}}},

Nous vous invitons à notre fête le ____________ à ______.

Adresse : ____________________

Merci de nous dire si vous pourrez venir.

Cordialement, ____________
""")


# ================================================================ tables
HEAD = PLAIN._replace(bold=True, fill="blue")
BOLD = PLAIN._replace(bold=True)
TITLE = PLAIN._replace(bold=True, color="blue")
INPUT = PLAIN._replace(fill="yellow")


class Table:
    """Writes cells of a new workbook."""

    def __init__(self, book, name):
        self.book, self.s = book, book.sheet
        self.s.name = name
        self.money = numfmt.currency_code()

    def row(self, r, values, style=PLAIN, c=0):
        for i, v in enumerate(values):
            self.cell(r, c + i, v, style)

    def cell(self, r, c, v, style=PLAIN, fmt=None):
        if isinstance(v, datetime.date):
            v, fmt = numfmt.to_serial(v), fmt or date_code()
        if v is not None or style != PLAIN or fmt:
            self.book.set(self.s, r, c, Cell(v, style._replace(fmt=fmt) if fmt else style))

    def widths(self, *widths):
        for c, w in enumerate(widths):
            self.book.set_width(self.s, c, w)


def months():
    n = 4 if get_language() == "fr" else 3
    return [m[:n].lower() if get_language() != "en" else m[:n] for m in
            _("January February March April May June July August September October November December").split()]


def budget(book):
    t = Table(book, say("Budget", "Бюджет", "Budget"))
    year = datetime.date.today().year
    t.cell(0, 0, say("Family budget", "Семейный бюджет", "Budget familial") + " %d" % year, TITLE)
    total = say("Total", "Итого", "Total")
    t.row(2, [""] + months() + [total], HEAD)
    groups = [(say("Income", "Доходы", "Revenus"), say(["Salary", "Other income"], ["Зарплата", "Прочие доходы"], ["Salaire", "Autres revenus"])),
              (say("Spending", "Расходы", "Dépenses"), say(
                  ["Food", "Home and utilities", "Transport", "Clothes", "Health", "Leisure", "Other"],
                  ["Продукты", "Жильё и коммунальные", "Транспорт", "Одежда", "Здоровье", "Отдых", "Прочее"],
                  ["Alimentation", "Logement et charges", "Transport", "Vêtements", "Santé", "Loisirs", "Autres"]))]
    r, sums = 3, []
    for name, lines in groups:
        t.cell(r, 0, name, BOLD)
        first = r + 1
        for ln in lines:
            r += 1
            t.cell(r, 0, "  " + ln)
            for c in range(1, 13):
                t.cell(r, c, None, PLAIN, "#,##0")
            t.cell(r, 13, "=SUM(B%d:M%d)" % (r + 1, r + 1), PLAIN, "#,##0")
        r += 1
        t.cell(r, 0, total + ": " + name.lower(), BOLD)
        for c in range(1, 14):
            col = "ABCDEFGHIJKLMN"[c]
            t.cell(r, c, "=SUM(%s%d:%s%d)" % (col, first + 1, col, r), BOLD, "#,##0")
        sums.append(r + 1)
        r += 2
    t.cell(r, 0, say("Left", "Остаток", "Reste"), HEAD)
    for c in range(1, 14):
        col = "ABCDEFGHIJKLMN"[c]
        t.cell(r, c, "=%s%d-%s%d" % (col, sums[0], col, sums[1]), HEAD, "#,##0;[Red]-#,##0")
    t.widths(26, *[9] * 12 + [11])
    book.assign(t.s, "freeze", (3, 1))
    t.s.r, t.s.c = 4, 1


def invoice(book):
    t = Table(book, say("Invoice", "Счёт", "Facture"))
    t.cell(0, 0, say("Invoice No. 1", "Счёт № 1", "Facture n° 1"), TITLE)
    t.row(1, [say("Date", "Дата", "Date"), datetime.date.today()])
    for i, name in enumerate(say(["Seller", "Buyer", "Bank details"], ["Продавец", "Покупатель", "Реквизиты"], ["Vendeur", "Client", "Coordonnées bancaires"])):
        t.cell(3 + i, 0, name, BOLD)
    t.row(7, say(["No.", "Description", "Quantity", "Unit", "Price", "Sum"], ["№", "Наименование", "Кол-во", "Ед.", "Цена", "Сумма"],
                 ["N°", "Désignation", "Quantité", "Unité", "Prix", "Montant"]), HEAD)
    for r in range(8, 18):
        t.cell(r, 0, '=IF(B%d="","",ROW()-8)' % (r + 1))
        t.cell(r, 3, say("pcs", "шт.", "u.") if r == 8 else None)
        t.cell(r, 4, None, PLAIN, t.money)
        t.cell(r, 5, '=IF(B%d="","",C%d*E%d)' % (r + 1, r + 1, r + 1), PLAIN, t.money)
    t.cell(8, 1, say("Goods or service", "Товар или услуга", "Article ou service"))
    t.cell(8, 2, 1)
    t.cell(8, 4, 1000, PLAIN, t.money)
    t.cell(18, 4, say("Subtotal", "Итого", "Total HT"), BOLD)
    t.cell(18, 5, "=SUM(F9:F18)", BOLD, t.money)
    t.cell(19, 3, say(0.2, 0.2, 0.2), INPUT, "0%")
    t.cell(19, 4, say("Tax", "НДС", "TVA"), BOLD)
    t.cell(19, 5, "=ROUND(F19*D20,2)", PLAIN, t.money)
    t.cell(20, 4, say("Total", "К оплате", "Total TTC"), HEAD)
    t.cell(20, 5, "=F19+F20", HEAD, t.money)
    t.cell(22, 0, say("Signature: ______________", "Руководитель ______________    Бухгалтер ______________", "Signature : ______________"))
    t.widths(24, 34, 10, 8, 14, 16)
    t.s.r, t.s.c = 3, 1


def loan(book):
    t = Table(book, say("Loan", "Кредит", "Prêt"))
    t.cell(0, 0, say("Loan calculator", "Расчёт кредита", "Calcul de prêt"), TITLE)
    names = say(["Amount", "Rate per year", "Term, months", "First payment"], ["Сумма кредита", "Ставка в год", "Срок, месяцев", "Первый платёж"],
                ["Montant", "Taux annuel", "Durée, mois", "Première échéance"])
    first = datetime.date.today().replace(day=1)
    values = [(1000000, t.money), (0.12, "0.00%"), (36, "0"), (first, None)]
    for r, (name, (v, fmt)) in enumerate(zip(names, values), 2):
        t.cell(r, 0, name)
        t.cell(r, 1, v, INPUT, fmt)
    for r, (name, f) in enumerate(zip(say(["Monthly payment", "Total paid", "Overpayment"], ["Платёж в месяц", "Всего будет выплачено", "Переплата"],
                                          ["Mensualité", "Total payé", "Coût du prêt"]),
                                      ["=IF(B4=0,B3/B5,-PMT(B4/12,B5,B3))", "=B8*B5", "=B9-B3"]), 7):
        t.cell(r, 0, name, BOLD)
        t.cell(r, 1, f, BOLD, t.money)
    t.row(11, say(["No.", "Date", "Payment", "Interest", "Principal", "Balance"], ["№", "Дата", "Платёж", "Проценты", "Долг", "Остаток"],
                  ["N°", "Date", "Échéance", "Intérêts", "Capital", "Reste dû"]), HEAD)
    for i in range(360):
        r = 12 + i
        n = r + 1
        prev = "$B$3" if i == 0 else "F%d" % (n - 1)
        t.cell(r, 0, '=IF(%d<=$B$5,%d,"")' % (i + 1, i + 1))
        t.cell(r, 1, '=IF(A%d="","",EDATE($B$6,A%d-1))' % (n, n), PLAIN, date_code())
        t.cell(r, 2, '=IF(A%d="","",$B$8)' % n, PLAIN, t.money)
        t.cell(r, 3, '=IF(A%d="","",%s*$B$4/12)' % (n, prev), PLAIN, t.money)
        t.cell(r, 4, '=IF(A%d="","",C%d-D%d)' % (n, n, n), PLAIN, t.money)
        t.cell(r, 5, '=IF(A%d="","",MAX(0,%s-E%d))' % (n, prev, n), PLAIN, t.money)
    t.widths(24, 18, 16, 16, 16, 18)
    book.assign(t.s, "freeze", (12, 0))
    t.s.r, t.s.c = 2, 1


def stock(book):
    t = Table(book, say("Stock", "Склад", "Stock"))
    t.cell(0, 0, say("Goods in stock", "Учёт товаров", "Suivi du stock"), TITLE)
    t.row(2, say(["Item", "At the start", "Received", "Issued", "Left", "Price", "Value", "Minimum", "Order"],
                 ["Товар", "Было", "Приход", "Расход", "Остаток", "Цена", "Стоимость", "Минимум", "Заказать"],
                 ["Article", "Début", "Entrées", "Sorties", "Reste", "Prix", "Valeur", "Minimum", "Commander"]), HEAD)
    for i in range(30):
        r = 3 + i
        n = r + 1
        if i < 2:
            t.row(r, [say("Paper", "Бумага", "Papier") if i == 0 else say("Pens", "Ручки", "Stylos"), 20 - 10 * i, 5, 8, None, 350 - 320 * i, None, 10])
        t.cell(r, 4, '=IF(A%d="","",B%d+C%d-D%d)' % (n, n, n, n))
        t.cell(r, 5, 350 - 320 * i if i < 2 else None, PLAIN, t.money)
        t.cell(r, 6, '=IF(A%d="","",E%d*F%d)' % (n, n, n), PLAIN, t.money)
        t.cell(r, 8, '=IF(A%d="","",IF(E%d<H%d,H%d-E%d,""))' % (n, n, n, n, n), PLAIN._replace(color="red", bold=True))
    t.cell(33, 0, say("Total", "Итого", "Total"), BOLD)
    t.cell(33, 6, "=SUM(G4:G33)", BOLD, t.money)
    t.widths(24, 13, 10, 10, 10, 13, 15, 10, 11)
    book.assign(t.s, "freeze", (3, 1))
    t.s.r, t.s.c = 3, 0


def timesheet(book):
    t = Table(book, say("Hours", "Табель", "Heures"))
    day = datetime.date.today().replace(day=1)
    n = calendar.monthrange(day.year, day.month)[1]
    t.cell(0, 0, say("Working hours", "Табель рабочего времени", "Relevé d'heures"), TITLE)
    t.row(2, say(["Date", "Start", "End", "Break, min", "Hours", "What was done"], ["Дата", "Начало", "Конец", "Перерыв, мин", "Часов", "Что сделано"],
                 ["Date", "Début", "Fin", "Pause, min", "Heures", "Travail"]), HEAD)
    for i in range(n):
        r = 3 + i
        d = day + datetime.timedelta(i)
        off = PLAIN._replace(color="red") if d.weekday() >= 5 else PLAIN
        t.cell(r, 0, d, off, "ddd " + date_code())
        t.cell(r, 1, None, PLAIN, "hh:mm")
        t.cell(r, 2, None, PLAIN, "hh:mm")
        t.cell(r, 4, '=IF(OR(B%d="",C%d=""),0,ROUND((C%d-B%d)*24-D%d/60,2))' % ((r + 1,) * 5), PLAIN, "0.00;-0.00;")
    t.cell(4 + n, 0, say("Total", "Итого", "Total"), BOLD)
    t.cell(4 + n, 4, "=SUM(E4:E%d)" % (3 + n), BOLD, "0.00")
    t.widths(17, 9, 9, 14, 9, 40)
    book.assign(t.s, "freeze", (3, 1))
    t.s.r, t.s.c = 3, 1


def grades(book):
    t = Table(book, say("Grades", "Журнал", "Notes"))
    t.cell(0, 0, say("Class register", "Журнал успеваемости", "Carnet de notes"), TITLE)
    t.row(2, [say("Name", "Фамилия, имя", "Nom")] + ["%d" % i for i in range(1, 16)] + [say("Average", "Средний", "Moyenne")], HEAD)
    for i in range(25):
        r = 3 + i
        t.cell(r, 16, '=IF(COUNT(B%d:P%d)=0,"",AVERAGE(B%d:P%d))' % ((r + 1,) * 4), BOLD, "0.0")
    t.cell(28, 0, say("Average", "Средний балл", "Moyenne"), BOLD)
    for c in range(1, 17):
        col = "ABCDEFGHIJKLMNOPQ"[c]
        t.cell(28, c, '=IF(COUNT(%s4:%s28)=0,"",AVERAGE(%s4:%s28))' % ((col,) * 4), BOLD, "0.0")
    t.widths(28, *[5] * 15 + [10])
    book.assign(t.s, "freeze", (3, 1))
    t.s.r, t.s.c = 3, 0


def chart(book):
    t = Table(book, say("Sales", "Продажи", "Ventes"))
    t.row(0, [say("Month", "Месяц", "Mois"), say("Plan", "План", "Prévu"), say("Fact", "Факт", "Réalisé"), "%"], HEAD)
    plan, fact = [100, 110, 120, 125, 130, 140], [96, 118, 121, 119, 137, 152]
    for i, m in enumerate(months()[:6]):
        t.row(1 + i, [m, plan[i], fact[i]])
        t.cell(1 + i, 3, "=C%d/B%d" % (i + 2, i + 2), PLAIN, "0%")
    t.cell(7, 0, say("Total", "Итого", "Total"), BOLD)
    for c, col in ((1, "B"), (2, "C")):
        t.cell(7, c, "=SUM(%s2:%s7)" % (col, col), BOLD)
    t.cell(7, 3, "=C8/B8", BOLD, "0%")
    book.changed()
    book.assign(t.s, "charts", (book.make_chart(t.s, (0, 0, 6, 2), "column", say("Plan and fact", "План и факт", "Prévu et réalisé")),))


# ================================================================ presentations
def talk():
    return say("""\
# Name of the presentation

Your name
{today}

---

## The problem

- what is wrong now
- who suffers from it
- how much it costs

---

## The solution

- what we propose
- why it works

Note:
Tell a short story here. Press S during the show to see these notes.

---

## Before and after

- how it was
- slow

|||

- how it will be
- fast

---

## Plan

| Step | When | Who |
|------|------|-----|
| One  |      |     |
| Two  |      |     |

---

# Thank you!

Questions?
""", """\
# Название презентации

Ваше имя
{today}

---

## Проблема

- что сейчас не так
- кому это мешает
- сколько это стоит

---

## Решение

- что мы предлагаем
- почему это сработает

Note:
Расскажите здесь короткую историю. Во время показа заметки видны по клавише S.

---

## Было и стало

- как было
- медленно

|||

- как будет
- быстро

---

## План

| Шаг    | Когда | Кто |
|--------|-------|-----|
| Первый |       |     |
| Второй |       |     |

---

# Спасибо!

Вопросы?
""", """\
# Titre de la présentation

Votre nom
{today}

---

## Le problème

- ce qui ne va pas
- qui en souffre
- combien cela coûte

---

## La solution

- ce que nous proposons
- pourquoi cela marche

Note:
Racontez ici une courte histoire. Pendant la projection, la touche S montre ces notes.

---

## Avant et après

- comment c'était
- lent

|||

- comment ce sera
- rapide

---

## Le plan

| Étape    | Quand | Qui |
|----------|-------|-----|
| Première |       |     |
| Deuxième |       |     |

---

# Merci !

Des questions ?
""")


# (program, name, what makes it)
ALL = [
    ("writer", N_("Business letter"), letter), ("writer", N_("Resume"), resume), ("writer", N_("Request for a leave"), request),
    ("writer", N_("Minutes of a meeting"), minutes), ("writer", N_("Invitation for a list of people"), invitation),
    ("sheets", N_("Family budget for a year"), budget), ("sheets", N_("Invoice"), invoice), ("sheets", N_("Loan and its schedule"), loan),
    ("sheets", N_("Goods in stock"), stock), ("sheets", N_("Working hours of the month"), timesheet),
    ("sheets", N_("Class register"), grades), ("sheets", N_("Table with a chart"), chart),
    ("slides", N_("Presentation of a project"), talk),
]


def fill_text(make):
    """The text with today's date; a line stays a line in the formatted document too."""
    lines = make().format(today=fmt_date(datetime.date.today())).split("\n")
    for i, (a, b) in enumerate(zip(lines, lines[1:])):
        if a and b and not (a + b).startswith(("-", "#", "|", "`")) and not b.startswith(("-", "#", "|", "`", "1", "2")):
            lines[i] = a + "  "
    return "\n".join(lines)


def new_book(make):
    from .sheet import Workbook
    book = Workbook()
    with book.edit():
        make(book)
    book.changed()
    book.forget_history()
    return book


def new_deck(make):
    from .deck import Deck, from_markdown
    deck = Deck()
    deck.slides = from_markdown(fill_text(make).replace("  \n", "\n"))
    return deck


def choose(asker):
    """The list of templates on the home screen."""
    from .database import samples
    from .shell import PROGRAMS
    bases = samples()[1:]
    rows = [(_(PROGRAMS[p][2]), _(name)) for p, name, _m in ALL] + [(_(PROGRAMS["base"][2]), n) for n, _f in bases]
    i = asker.ui.columns(_("New from a template"), rows, (_("Program"), _("Document")))
    if i is not None:
        create(asker, i, bases)


def create(asker, i, bases):
    office = asker.office
    if i >= len(ALL):
        from .cards import Cards
        app = office.app("base")
        d = Cards()
        name, fields = bases[i - len(ALL)]
        d.fields = tuple(fields)
        d.title = name
        app._add(d)
    else:
        program, name, make = ALL[i]
        app = office.app(program)
        if program == "writer":
            app.new_text(fill_text(make), "markdown")
        else:
            d = new_book(make) if program == "sheets" else new_deck(make)
            d.title = _(name)
            app._add(d)
    app.message(_("New document: %s") % (_(ALL[i][1]) if i < len(ALL) else bases[i - len(ALL)][0]))
    asker.leave(app)
