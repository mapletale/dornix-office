# Dornix Office

[![tests](https://github.com/mapletale/dornix-office/actions/workflows/tests.yml/badge.svg)](https://github.com/mapletale/dornix-office/actions/workflows/tests.yml)
[![license: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

[По-русски](README.ru.md)

An office suite for the terminal, in the spirit of MS Works: a text editor, a spreadsheet, a
database, slides, a calendar and an address book behind one home screen. The programs share the
menus, keys, themes and dialogs of [Dornix Editor (DED)](https://github.com/mapletale/dornix-editor),
which is the text editor of the suite, with everything it can do.

![Home screen](docs/home.png)

## Installation

```sh
pipx install git+https://github.com/mapletale/dornix-office
# or from a cloned checkout
pip install .
```

Requires Python 3.8+. The command is `dornix` (`dornix-office` does the same).

```sh
dornix                         # home screen
dornix sheets                  # one program at once: writer, sheets, base, slides, calendar, contacts
dornix report.docx sales.xlsx  # open files, each in its own program
dornix base prices.csv         # a table as a database
dornix sales.xlsx -c sales.csv # convert without opening a window
```

## Programs

### Dornix Editor (DED)

All of Dornix Editor (DED): blocks, box drawing, spell checking, macros, bookmarks, encodings, encrypted files,
a book reader, comparison of files. The office adds:

- Word and LibreOffice documents (DOCX, DOC, ODT, RTF) and PDF open as Markdown and are saved with headings, bold, lists and tables
- export with formatting to DOCX, ODT, RTF, HTML and PDF
- mail merge: `{{Name}}` is filled in from the contacts, a database or a table

![Dornix Editor (DED)](docs/text.png)

### Sheets

- XLSX, XLS, XLSB, ODS, CSV and other formats
- more than 400 functions, named in English, Russian or French, with completion and hints
- several sheets, frozen panes, number formats, notes, named ranges, merged cells
- sorting, filters, pivot tables, goal seek, statistics of a block
- column, bar, line, area and pie charts, drawn in the terminal and saved into XLSX

![Sheets](docs/sheets.png)
![Chart](docs/chart.png)

### Database

- a list and a card of one record, eight types of fields, calculated ones among them
- filters that can be remembered, sorting, reports with groups and totals
- ready databases: things at home, library, income and spending, orders, recipes
- tables of CSV, XLSX, ODS and DBF go in and out

![Database](docs/base.png)

### Slides

- a list of slides, the text in Markdown, a preview and notes for the speaker
- a full-screen show in the terminal with notes, a clock and a black screen
- PPTX for PowerPoint and LibreOffice Impress, HTML that shows itself in a browser, Markdown, PDF

![Slides](docs/slides.png)

### Calendar and contacts

- month, week, day, "what is ahead" and tasks; type `14:30 Dentist` and it is there
- repeated events, reminders while the office is open, birthdays from the contacts
- contacts with groups, labels for envelopes, search of duplicates, a letter to a person
- standard files: iCalendar (.ics) and vCard (.vcf), saved by themselves

![Calendar](docs/calendar.png)

There are also 19 templates (letter, CV, budget, invoice, loan, working hours and so on), and the calculator and
the book reader of DED are on the home screen.

## Files

| Program  | Opens and saves               | Also opens                                                | Export         |
|----------|-------------------------------|-----------------------------------------------------------|----------------|
| Text     | DOCX, ODT, RTF, TXT, MD, any text | DOC, DOT, DOCM, DOTX, PDF, WRI, OTT, FODT, SXW, MHT, XML of Word 2003, FB2, EPUB | HTML, PDF, RTF |
| Sheets   | XLSX, ODS, CSV, TSV           | XLS, XLT, XLSM, XLTX, XLSB, OTS, FODS, SXC, SLK, DIF, HTML, XML of Excel 2003 | HTML, PDF |
| Slides   | PPTX, MD                      | PPT, PPS, POT, PPTM, PPSX, POTX, ODP, OTP, FODP, SXI      | HTML, PDF      |
| Database | DXDB (JSON inside)            | DBF and everything that Sheets open                       | XLSX, CSV, ODS, HTML |
| Calendar | ICS                           |                                                           | CSV, HTML      |
| Contacts | VCF                           | CSV                                                       | CSV, HTML      |

- Old files are read by the office itself: Word from version 2 on, Excel from version 3 on, PowerPoint from 97 on.
- What a file is, is decided by its content: a web page or a CSV named `report.xls` opens too.
- Files with a password of Word, Excel, PowerPoint or LibreOffice open after the password is typed.
- A file of the middle column is saved under a new name, as DOCX, XLSX or PPTX. The original stays as it was.
- Formulas in XLS, XLSB and XLSX stay formulas. Where one cannot be calculated here, the answer kept in the file is shown.
- Before anything of a file is lost by saving (macros, pictures in a text, pivot tables), the office says what.

Two things need LibreOffice on the computer: export to PDF, and files that only it can read: WordPerfect, MS Works
(WPS, WKS), Lotus 1-2-3 and Quattro Pro, Pages, Numbers, Keynote, HWP, PowerPoint 4 and 95. It works in the background.

The readers were tried on 1,250 files of the [Apache POI](https://poi.apache.org) test collection, many of them damaged
on purpose. All but 33 open without LibreOffice (18 more ask for a password), and 100,000 formulas were compared with the
answers that Excel had saved.

When a complicated file is opened and saved here, what the terminal cannot show may be lost: fonts, macros,
animation, pictures inside sheets. The office warns about it. Keep the original of such a file.

## Main keys

| Key                | Action                                    |
|--------------------|-------------------------------------------|
| F1                 | help for the program                      |
| F2, F3             | save, open                                |
| F10 or Alt+letter  | menu                                      |
| Alt+Q or F11       | home screen, the programs stay open       |
| Ctrl+F6            | next open program                         |
| F6, Alt+1...9      | windows                                   |
| Ctrl+Z, Ctrl+Y     | undo, redo                                |
| Alt+=              | calculator (in the sheets: sum)           |
| Alt+X              | leave the program                         |

The mouse works too. The language (English, Russian, French) and the colors are in the View menu.

## Safety of the work

- unsaved work is copied aside while you type and offered back after a crash or a power cut
- files are replaced only when the new copy is written in full
- any document can be encrypted with a password (the open [age](https://age-encryption.org) format)

The calendar and the contacts are in `~/.local/share/dornix-office/`, the settings are in `~/.config/ded/`
(shared with DED) and `~/.config/dornix-office/`.

## What is not here

The modem program of MS Works ("Communications") was left out.

## Development

```sh
pip install -e . pytest pyte
python -m pytest
```

The tests start the programs in a real pseudo-terminal. License: MIT.
