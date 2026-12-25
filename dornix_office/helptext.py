"""Help (F1): what is common to all programs, then the program itself, in three languages."""

import re
import textwrap

COMMON = {"en": """
## In every program
  F1 help            F2, Ctrl+S save       Shift+F2 save as
  F3, Ctrl+O open    F7, Ctrl+F find       Shift+F7 find next
  F10 menu           Ctrl+Z / Ctrl+Y       undo / redo
  F6 next window     Alt+1...Alt+9         window by number
  Alt+letter         opens a menu; letters work in any keyboard layout
  Alt+Q, F11         home screen, everything stays open
  Ctrl+F6            next open program
  Alt+=, Ctrl+F9     calculator (in the sheets Alt+= is the sum)
  Ctrl+W             close the document       Alt+X leave the program

## Safety
  Unsaved work is copied aside while you type. After a power cut start
  dornix again, it will offer to restore it.
  File - Encrypt with password protects any document (AES, age format).
""", "ru": """
## Во всех программах
  F1 справка         F2, Ctrl+S сохранить  Shift+F2 сохранить как
  F3, Ctrl+O открыть F7, Ctrl+F найти      Shift+F7 искать дальше
  F10 меню           Ctrl+Z / Ctrl+Y       отменить / повторить
  F6 следующее окно  Alt+1...Alt+9         окно по номеру
  Alt+буква          открывает меню; буквы работают в любой раскладке
  Alt+Q, F11         главный экран, всё остаётся открытым
  Ctrl+F6            следующая открытая программа
  Alt+=, Ctrl+F9     калькулятор (в таблицах Alt+= - сумма)
  Ctrl+W             закрыть документ         Alt+X выйти из программы

## Сохранность
  Несохранённая работа сама копируется в сторону, пока вы печатаете.
  После сбоя запустите dornix снова, он предложит восстановить её.
  Файл - Зашифровать паролем защищает любой документ (AES, формат age).
""", "fr": """
## Dans tous les programmes
  F1 aide            F2, Ctrl+S enregistrer  Maj+F2 enregistrer sous
  F3, Ctrl+O ouvrir  F7, Ctrl+F chercher     Maj+F7 suivant
  F10 menu           Ctrl+Z / Ctrl+Y         annuler / rétablir
  F6 fenêtre suivante  Alt+1...Alt+9         fenêtre par numéro
  Alt+lettre         ouvre un menu
  Alt+Q, F11         écran d'accueil, tout reste ouvert
  Ctrl+F6            programme ouvert suivant
  Alt+=, Ctrl+F9     calculatrice (dans le tableur, Alt+= est la somme)
  Ctrl+W             fermer le document       Alt+X quitter le programme

## Sécurité
  Le travail non enregistré est copié à part pendant la frappe. Après une
  coupure, relancez dornix : il proposera de le restaurer.
  Fichier - Chiffrer protège tout document (AES, format age).
"""}

HELP = {
    "home": {"en": """\
## Home screen
  Arrows, Enter      choose and start a program
  1...9              start by number
  Tab, Down          recent files
  F2 Dornix Editor (DED)  F4 sheets  F5 database  F6 slides  F7 calendar  F8 contacts
  F9                 ready templates: letter, budget, invoice, loan...
  F3                 open any file: the right program is found by its type
  View               currency, decimal comma, first day of the week, reminders

## From the command line
  dornix                      home screen
  dornix sheets               one program at once
  dornix report.docx a.xlsx   open files
  dornix a.xlsx -c a.csv      convert without a window
""", "ru": """\
## Главный экран
  Стрелки, Enter     выбрать и запустить программу
  1...9              запустить по номеру
  Tab, вниз          последние файлы
  F2 Dornix Editor (DED)  F4 таблицы  F5 база  F6 слайды  F7 календарь  F8 контакты
  F9                 готовые шаблоны: письмо, бюджет, счёт, кредит...
  F3                 открыть любой файл: программа найдётся по его типу
  Вид                валюта, запятая в числах, первый день недели, напоминания

## Из командной строки
  dornix                      главный экран
  dornix sheets               сразу одна программа
  dornix report.docx a.xlsx   открыть файлы
  dornix a.xlsx -c a.csv      преобразовать, не открывая окна
""", "fr": """\
## Écran d'accueil
  Flèches, Entrée    choisir et lancer un programme
  1...9              lancer par numéro
  Tab, Bas           fichiers récents
  F2 Dornix Editor (DED)  F4 tableur  F5 base  F6 diapos   F7 agenda   F8 contacts
  F9                 modèles : lettre, budget, facture, prêt...
  F3                 ouvrir un fichier : le programme suit son type
  Affichage          monnaie, virgule, premier jour de la semaine, rappels

## En ligne de commande
  dornix                      écran d'accueil
  dornix sheets               un programme tout de suite
  dornix report.docx a.xlsx   ouvrir des fichiers
  dornix a.xlsx -c a.csv      convertir sans fenêtre
"""},
    "writer": {"en": """\
## Dornix Editor (DED) in Dornix Office
  Everything below is Dornix Editor (DED). The office adds:
  DOCX, ODT, RTF     open as Markdown and are saved back with formatting
  DOC, PDF, WRI...   open the same way and are saved as DOCX
  Shift+F4           headings, bold, lists, tables, contents, new page
  File - Export with headings and tables    DOCX, ODT, RTF, HTML, PDF
  Tools - Mail merge: letters from a list   {{Name}} from contacts or a table
  Alt+Q, F11 home screen      Ctrl+F6 next program

  # Heading   **bold**   *italic*   - list   1. list   > quotation
  -> to the right      -> in the center <-      | table | table |
""", "ru": """\
## Dornix Editor (DED) в Dornix Office
  Всё, что ниже, - это Dornix Editor (DED). Офис добавляет:
  DOCX, ODT, RTF     открываются как Markdown и сохраняются с оформлением
  DOC, PDF, WRI...   открываются так же, а сохраняются как DOCX
  Shift+F4           заголовки, жирный, списки, таблицы, оглавление, страница
  Файл - Экспорт с заголовками и таблицами  DOCX, ODT, RTF, HTML, PDF
  Сервис - Рассылка писем по списку         {{Имя}} из контактов или таблицы
  Alt+Q, F11 главный экран    Ctrl+F6 следующая программа

  # Заголовок   **жирный**   *курсив*   - список   1. список   > цитата
  -> справа            -> по центру <-           | таблица | таблица |
""", "fr": """\
## Dornix Editor (DED) dans Dornix Office
  Tout ce qui suit est Dornix Editor (DED). La suite ajoute :
  DOCX, ODT, RTF     s'ouvrent en Markdown et gardent leur mise en forme
  DOC, PDF, WRI...   s'ouvrent de même et sont enregistrés en DOCX
  Maj+F4             titres, gras, listes, tableaux, sommaire, page
  Fichier - Exporter avec titres et tableaux   DOCX, ODT, RTF, HTML, PDF
  Outils - Publipostage                        {{Nom}} des contacts ou d'un tableau
  Alt+Q, F11 écran d'accueil    Ctrl+F6 programme suivant

  # Titre   **gras**   *italique*   - liste   1. liste   > citation
  -> à droite          -> au centre <-           | tableau | tableau |
"""},
    "sheets": {"en": """\
## Cells
  Just type          a number, text, a date, or a formula that begins with =
  F4, Enter in edit  change the cell; Esc leaves it as it was
  Tab / Enter        to the right / down; Enter after Tabs returns to the column
  Shift+arrows       select       Ctrl+A everything     Ctrl+Space column
  Ctrl+G             go to a cell, a range or a name
  Del                clear        Ctrl+D fill down      Ctrl+E fill to the right
  F8, Ctrl+K         delete rows  Ctrl+PgUp / Ctrl+PgDn other sheet

## Formulas
  =A1*1.2   =SUM(B2:B9)   =IF(A1>5,"yes","no")   =Sheet2!A1   =A1&" pcs"
  F9, Alt+=          sum of the cells above or to the left
  Shift+F3           list of functions with their arguments
  Tab in a formula   finishes the name of a function
  Arrows after = + ( choose cells right on the sheet, F4 there sets the $
  Names of functions can be written in your language or in English.

## More
  Shift+F9           chart of the table at the cursor
  F5 date  Ctrl+T time  F12 note  Ctrl+B bold  Ctrl+U underline
  Alt+C              copy as a table with frames, for a text
  Data menu          sort, filter, pivot table, goal seek, statistics
""", "ru": """\
## Ячейки
  Просто печатайте   число, текст, дату или формулу, она начинается с =
  F4                 изменить ячейку; Esc оставит, как было
  Tab / Enter        вправо / вниз; Enter после Tab вернётся к столбцу
  Shift+стрелки      выделить     Ctrl+A всё            Ctrl+пробел столбец
  Ctrl+G             перейти к ячейке, диапазону или имени
  Del                очистить     Ctrl+D заполнить вниз Ctrl+E вправо
  F8, Ctrl+K         удалить строки   Ctrl+PgUp / Ctrl+PgDn другой лист

## Формулы
  =A1*1,2   =СУММ(B2:B9)   =ЕСЛИ(A1>5;"да";"нет")   =Лист2!A1   =A1&" шт."
  F9, Alt+=          сумма ячеек сверху или слева
  Shift+F3           список функций с аргументами
  Tab в формуле      дописывает имя функции
  Стрелки после = + ( выбирают ячейки прямо на листе, F4 ставит там $
  Имена функций можно писать и по-русски, и по-английски.

## Ещё
  Shift+F9           диаграмма таблицы, в которой стоит курсор
  F5 дата  Ctrl+T время  F12 примечание  Ctrl+B жирный  Ctrl+U подчёркнутый
  Alt+C              копировать таблицей с рамкой, для текста
  Меню Данные        сортировка, фильтр, сводная, подбор параметра, статистика
""", "fr": """\
## Cellules
  Tapez simplement   un nombre, un texte, une date ou une formule avec =
  F4                 modifier la cellule ; Échap la laisse telle quelle
  Tab / Entrée       à droite / en bas ; Entrée après Tab revient à la colonne
  Maj+flèches        sélectionner  Ctrl+A tout          Ctrl+Espace colonne
  Ctrl+G             aller à une cellule, une plage ou un nom
  Suppr              effacer      Ctrl+D recopier en bas   Ctrl+E à droite
  F8, Ctrl+K         supprimer des lignes   Ctrl+PgPréc / PgSuiv autre feuille

## Formules
  =A1*1,2   =SOMME(B2:B9)   =SI(A1>5;"oui";"non")   =Feuille2!A1
  F9, Alt+=          somme des cellules au-dessus ou à gauche
  Maj+F3             liste des fonctions et de leurs arguments
  Tab en formule     complète le nom d'une fonction
  Flèches après = + ( choisissent les cellules, F4 y met les $
  Les noms de fonctions s'écrivent en français ou en anglais.

## Encore
  Maj+F9             graphique du tableau sous le curseur
  F5 date  Ctrl+T heure  F12 note  Ctrl+B gras  Ctrl+U souligné
  Alt+C              copier en tableau encadré, pour un texte
  Menu Données       tri, filtre, tableau croisé, valeur cible, statistiques
"""},
    "base": {"en": """\
## Records
  Type               changes the field, Enter or Tab goes to the next one
  Ins, Down at the end   new record       F8 delete        Ctrl+D duplicate
  F4                 list or card (one record on the screen)
  PgUp / PgDn        in the card: previous / next record
  F4 in a date       calendar         Ctrl+G  record by number

## Finding
  F5                 filter with up to several conditions
  Shift+F5           only with the same value as here
  F6                 sort             Records menu: remember a filter
  F9                 report with groups and totals: screen, printer, file

## Fields
  text, long text, number, money, date, yes or no, one of a list, calculated
  A calculated field is a formula with names in brackets: [Price]*[Count]
  File - Import      CSV, XLSX, XLS, DBF       Export: CSV, XLSX, HTML
  Letters by these records: Text - Tools - Mail merge: letters from a list
""", "ru": """\
## Записи
  Печатайте          поле изменится, Enter или Tab перейдёт к следующему
  Ins, вниз в конце  новая запись     F8 удалить       Ctrl+D дублировать
  F4                 список или карточка (одна запись на экране)
  PgUp / PgDn        в карточке: предыдущая / следующая запись
  F4 в дате          календарь        Ctrl+G  запись по номеру

## Поиск
  F5                 фильтр с несколькими условиями
  Shift+F5           только с таким же значением, как здесь
  F6                 порядок          меню Записи: запомнить фильтр
  F9                 отчёт с группами и итогами: экран, принтер, файл

## Поля
  текст, длинный текст, число, деньги, дата, да или нет, список, вычисляемое
  Вычисляемое поле - формула с названиями в скобках: [Цена]*[Количество]
  Файл - Добавить    CSV, XLSX, XLS, DBF       Экспорт: CSV, XLSX, HTML
  Письма по этим записям: Текст - Сервис - Рассылка писем по списку
""", "fr": """\
## Fiches
  Tapez              le champ change, Entrée ou Tab passe au suivant
  Inser, Bas à la fin   nouvelle fiche   F8 supprimer    Ctrl+D dupliquer
  F4                 liste ou fiche (une seule à l'écran)
  PgPréc / PgSuiv    fiche précédente / suivante
  F4 dans une date   calendrier       Ctrl+G  fiche par numéro

## Recherche
  F5                 filtre à plusieurs conditions
  Maj+F5             seulement la même valeur qu'ici
  F6                 tri              menu Fiches : mémoriser un filtre
  F9                 rapport avec groupes et totaux : écran, papier, fichier

## Champs
  texte, texte long, nombre, argent, date, oui ou non, liste, calculé
  Un champ calculé est une formule, noms entre crochets : [Prix]*[Quantité]
  Fichier - Importer CSV, XLSX, XLS, DBF       Exporter : CSV, XLSX, HTML
  Lettres d'après ces fiches : Texte - Outils - Publipostage
"""},
    "slides": {"en": """\
## Writing slides
  Tab                next part: list, title, text, notes
  Enter in the title goes on to the text; Esc returns to the list
  F9 new slide       Ctrl+D duplicate      F8 delete
  Alt+Up / Alt+Down  in the list: move the slide
  Ctrl+PgUp / PgDn   other slide           F4 title slide or text

## Text is Markdown
  - item             Enter begins the next item, Alt+Right makes it deeper
  1. item            numbered list
  **bold** *italic*  Ctrl+B, Ctrl+T        ### heading inside a slide
  |||                on a line of its own: two columns
  ![name](file.png)  picture, menu Insert  | a | b |  table

## The show
  F5 from this slide, Shift+F5 from the beginning, Esc ends it
  Right, Space / Left   next / previous     number and Enter   go to
  S notes     T clock     B black screen    F1 all keys

  Shift+F9 colors.   PPTX opens in PowerPoint; HTML shows itself in a browser.
""", "ru": """\
## Как писать слайды
  Tab                следующая часть: список, заголовок, текст, заметки
  Enter в заголовке  переходит к тексту; Esc возвращает к списку
  F9 новый слайд     Ctrl+D дублировать    F8 удалить
  Alt+вверх / вниз   в списке: переставить слайд
  Ctrl+PgUp / PgDn   другой слайд          F4 титульный или обычный

## Текст пишется в Markdown
  - пункт            Enter начнёт следующий, Alt+вправо сделает глубже
  1. пункт           нумерованный список
  **жирный** *курсив*  Ctrl+B, Ctrl+T      ### заголовок внутри слайда
  |||                на отдельной строке: две колонки
  ![имя](file.png)   картинка, меню Вставка   | а | б |  таблица

## Показ
  F5 с этого слайда, Shift+F5 с начала, Esc заканчивает
  Вправо, пробел / влево   дальше / назад   номер и Enter   перейти
  S заметки   T часы   B чёрный экран       F1 все клавиши

  Shift+F9 цвета.   PPTX откроется в PowerPoint; HTML показывает себя в браузере.
""", "fr": """\
## Écrire des diapos
  Tab                partie suivante : liste, titre, texte, notes
  Entrée dans le titre passe au texte ; Échap revient à la liste
  F9 nouvelle diapo  Ctrl+D dupliquer      F8 supprimer
  Alt+Haut / Bas     dans la liste : déplacer la diapo
  Ctrl+PgPréc / PgSuiv  autre diapo        F4 diapo de titre ou de texte

## Le texte est en Markdown
  - point            Entrée commence le suivant, Alt+Droite l'approfondit
  1. point           liste numérotée
  **gras** *italique*  Ctrl+B, Ctrl+T      ### titre dans une diapo
  |||                seul sur une ligne : deux colonnes
  ![nom](file.png)   image, menu Insertion | a | b |  tableau

## La projection
  F5 depuis cette diapo, Maj+F5 depuis le début, Échap termine
  Droite, Espace / Gauche   suivante / précédente   numéro et Entrée
  S notes     T horloge     B écran noir    F1 toutes les touches

  Maj+F9 couleurs.   PPTX s'ouvre dans PowerPoint ; HTML dans un navigateur.
"""},
    "calendar": {"en": """\
## Calendar
  1...5              month, week, day, what is ahead, tasks
  Arrows             another day      PgUp / PgDn  another month
  Tab                into the list of the day and back
  Just type          14:30 Dentist     14:30-15:30 Meeting     Holiday
  F9 event   F6 task   F4 change   F8 delete   Ctrl+D duplicate
  Space              a task is done    F5 today     Ctrl+G go to a date

  Events can repeat and remind of themselves while the office is open. Birthdays come from the contacts.
  Your calendar is saved by itself in the iCalendar format (.ics), which
  phones and mail programs understand. File - Import adds other calendars.
""", "ru": """\
## Календарь
  1...5              месяц, неделя, день, что впереди, задачи
  Стрелки            другой день      PgUp / PgDn  другой месяц
  Tab                в список дня и обратно
  Просто печатайте   14:30 Стоматолог     14:30-15:30 Встреча     Праздник
  F9 событие   F6 задача   F4 изменить   F8 удалить   Ctrl+D дублировать
  Пробел             задача выполнена  F5 сегодня   Ctrl+G перейти к дате

  События могут повторяться и напоминать о себе, пока офис открыт. Дни рождения берутся из контактов.
  Ваш календарь сохраняется сам в формате iCalendar (.ics), его понимают
  телефоны и почтовые программы. Файл - Добавить читает другие календари.
""", "fr": """\
## Agenda
  1...5              mois, semaine, jour, à venir, tâches
  Flèches            autre jour       PgPréc / PgSuiv  autre mois
  Tab                dans la liste du jour et retour
  Tapez simplement   14:30 Dentiste     14:30-15:30 Réunion     Congé
  F9 événement   F6 tâche   F4 modifier   F8 supprimer   Ctrl+D dupliquer
  Espace             tâche terminée    F5 aujourd'hui   Ctrl+G aller à la date

  Les événements peuvent se répéter et se rappeler à vous tant que la suite
  est ouverte. Les anniversaires viennent des contacts.
  L'agenda s'enregistre tout seul au format iCalendar (.ics), compris par les
  téléphones et les messageries. Fichier - Importer lit d'autres agendas.
"""},
    "contacts": {"en": """\
## Contacts
  Just type          the list narrows to a name, a phone or a note; Esc - all
  F9, Ins new        F4, Enter change      F8 delete
  F5                 only one group        F6  letter to this person
  Ctrl+C             copy the card; the Edit menu copies the email or phone

  File - Import      vCard or CSV from a phone, Google, Outlook
  Labels for envelopes, birthdays and joining of duplicates are in the menus.
  The address book is saved by itself in the vCard format (.vcf).
""", "ru": """\
## Контакты
  Просто печатайте   список сузится до имени, телефона, заметки; Esc - все
  F9, Ins новый      F4, Enter изменить    F8 удалить
  F5                 только одна группа    F6  письмо этому человеку
  Ctrl+C             копировать карточку; меню Правка копирует почту и телефон

  Файл - Добавить    vCard или CSV из телефона, Google, Outlook
  Наклейки на конверты, дни рождения и объединение повторов есть в меню.
  Адресная книга сохраняется сама в формате vCard (.vcf).
""", "fr": """\
## Contacts
  Tapez simplement   la liste se réduit à un nom, un téléphone ; Échap - tous
  F9, Inser nouveau  F4, Entrée modifier   F8 supprimer
  F5                 un seul groupe        F6  lettre à cette personne
  Ctrl+C             copier la fiche ; le menu Edition copie courriel, téléphone

  Fichier - Importer vCard ou CSV d'un téléphone, de Google, d'Outlook
  Étiquettes, prochains anniversaires et réunion des doublons sont dans les
  menus. Le carnet s'enregistre tout seul au format vCard (.vcf).
"""},
}


def help_text(name, lang):
    lang = lang if lang in COMMON else "en"
    own = HELP[name][lang]
    if name == "writer":
        from ded import helptext
        return own + "\n" + helptext.help_text(lang)
    return own + COMMON[lang]


def fitted(text, width):
    """Lines that are too long go on under the second column."""
    out = []
    for line in text.split("\n"):
        m = re.match(r"\s*(\S+( \S+)*\s{2,}(- )?)?", line)
        indent = len(m.group(0))
        if len(line) <= width or line.startswith("## ") or indent > width - 20:
            out.append(line)
            continue
        out += textwrap.wrap(line, width, subsequent_indent=" " * indent, drop_whitespace=True, break_on_hyphens=False)
    return "\n".join(out)
