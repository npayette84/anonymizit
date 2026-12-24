# Anonymizit

Anonymize Word, PowerPoint, Excel, PDF, scanned and text files, and videos, on your own computer. No account, no key, no cloud: once it is installed and has its models, it makes no network call.

This is a part of a larger plan. Documents, workbooks and videos work today. Full voice replacement comes later.

## What it does

| In the file | What happens |
|---|---|
| Names of people, companies, places and products, emails, phones, addresses, ID and card numbers | Always replaced |
| Job titles, amounts, percentages, dates, contract, file and course numbers, headcounts, any other number that could be traced | Replaced, unless you pass `--keep-details` |
| Macros in an Excel workbook | Kept, without comments. Names, passwords, paths and amounts in the code are replaced. Or taken out with `--macros remove` |
| Numbers in an Excel workbook | Moved. The gaps between them that the workbook compares, like budget against actual, stay exact, and so do the formulas |
| Pivot tables in a workbook | Built again from the cleaned cells. What the old one remembered goes |
| Logos and other pictures | Always covered. A harmless picture can be kept after a person looks at it |
| Author, comments, tracked changes, hidden text, attachments, links, GPS position and other hidden parts | Always removed |
| QR codes and barcodes in pictures, scans, PDFs and videos | Always covered |
| Faces in a video | Always blurred, or covered with `--faces box` |
| Names, amounts and the rest of this list on the screen of a video | Covered, with the same labels as in documents |
| The sound of a video | Taken out, or masked with `--voice mask` |

Word, PowerPoint, Excel and text files get labels (`COMPANY_1`, `AMOUNT_3`). The same name gets the same label everywhere, also across files done in one command. In PDFs the text is deleted from the file and a black box with the label takes its place. Scanned pages get solid boxes.

A name on your list is also found in capitals, without its accents, with a space between all its letters, and when the end of a line cuts it in two.

The result is read again before it is written. If something that was found is still there, or anything that looks like an e-mail address or a phone number, nothing is written and the command says why. This check cannot know a name that nobody found in the first place, so a person still has to read the result.

## Install

It needs Python 3.11 or newer. From this folder:

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -e ".[names,titles,ocr,video]"
python -m spacy download en_core_web_md
python -m spacy download fr_core_news_md
python -m anonymizit.download
```

Old Excel files (`.xls`) also need [LibreOffice](https://www.libreoffice.org) on the same computer. No other type of file does.

`names` and `titles` find names and job titles nobody listed, `ocr` reads scans and pictures, and `video` adds videos. For the voice mask, also run `pip install -e ".[voice]"`. It is built on your computer, so it needs a C++ compiler. Without them, anonymizit goes by your list and fixed patterns only, and says so in its report.

The last line fetches the model for `titles`, GLiNER, once: 600 MB from huggingface.co, one fixed version, checked when it arrives. It is kept in `~/.cache/anonymizit`, or in the folder that `ANONYMIZIT_MODELS` names. It needs about 1.5 GB of memory while it runs. On a computer with four cores, a sentence takes a fraction of a second and a paragraph of 250 words about one second.

## Use

```bash
anonymizit contract.docx -o out/contract-clean.docx --name "Boreal Freight Demo Inc. | Boreal | BFD" --review private/
```

1. **List the names you know.** This is the step that helps most. Use `--name` for one, or `--known names.txt` for a file with one name per line and its other spellings after `|`. Start a line with `person:`, `product:`, `place:` or `address:` when it is not a company.
2. **Read the report.** `contract-clean.report.md` sits beside the result and says what was replaced and what a person should look at. It never holds an original value.
3. **Look in the review folder.** `possible-names.txt` lists words that could still be names. Move the real ones to your list and run again. `pictures.html` shows the covered pictures with a code for each, for `--keep-picture CODE`. This folder shows originals, so keep it private and delete it afterwards.

Several files at once go to a folder: `anonymizit *.pdf -o out/`. Results are named `document-1-anonymized.pdf`, because a file name can hold a name too. When a later file names somebody that an earlier one only calls by the surname, the earlier one is done again. A file that is already there and does not come from anonymizit is only replaced with `--overwrite`.

### Workbooks

```bash
anonymizit budget.xlsx -o out/budget-clean.xlsx --name "Boreal Freight Demo Inc." --review private/
```

Names get labels, and each typed amount gets another amount in its place. The formulas stay as they are, so the file still works.

- **What stays exact:** gaps that the workbook works out, like budget less actual, this year less last year, or what remains of a budget. Rules like `=IF(D5>5000,"Over","OK")` decide the same way wherever that is possible.
- **What moves:** every other amount, and with it the totals, profits, balances and percentages.
- **What stays real:** dates, years, percentages and rates that somebody typed, and quantities or prices that amounts are multiplied by. The report lists each place. Days of birth move.
- **Results that somebody typed** instead of a formula, like totals, differences, shares, commissions and bank balances, are recognized and worked out anew, so they fit the new amounts.

**Old workbooks (`.xls`, Excel 97 to 2003)** come out as `.xlsx`. LibreOffice writes the file anew in a private folder that is deleted afterwards, also when you stop the command, without running macros or opening other files. Only a process that is killed by force, or a power cut, can leave that folder behind, with a copy of the source in it, among the temporary files of the computer. Then every typed number and text is compared with the old file, what the formulas showed is taken from there, and the new file is cleaned like any other workbook.

`--gaps all` also keeps the profits and balances. Then the real ones are in the file, and the report says so.

**Pivot tables** still work in the result. A pivot table keeps its own copy of its source, also of rows and customers that were deleted long ago. That copy never goes into the result. A new pivot table is written from the cleaned cells, with the same rows, columns, filters and items that are taken out. The numbers it shows are worked out again, and formulas that read them follow, `GETPIVOTDATA` too. Excel refreshes it when it opens the file.

Before that, anonymizit works out what the old pivot table shows. If that is not the same to the last number, for example because the source changed after the last refresh, the pivot table is taken out and its cells stay as ordinary cells. The report says which one and why. Refresh all pivot tables and save before you start, then most of them can stay.

A gap is a real number. Somebody who knows one real amount in a table can add the gaps to it and work out the others. And when a gap is the same share of every amount, like a raise of 3% for everybody, the gap alone gives the amounts away. The report warns about that.

### Workbooks with macros

```bash
anonymizit tool.xlsm -o out/tool-clean.xlsm --name "Boreal Freight Demo Inc." --review private/
```

No macro is ever run. The code is read as text, cleaned, and written into a new file. The compiled copies that Excel keeps beside the code are left out, because they still hold the old text. Excel makes new ones when it opens the file.

- **Names** get the same labels as in the cells, so `Worksheets("Boreal")` and `Case "Boreal"` still find what they look for. A macro, variable, module or sheet with a name in it, like `ImportBorealBudget`, is called `Name_1` everywhere: in the code, in formulas and behind buttons.
- **Passwords, keys, users, servers, folders and files** get labels too. In a line that speaks of a password or a user, every text counts as one, apart from the word "password" itself, names of sheets and the like. The macros need yours back before they can open anything. The report says on which lines, and it lists messages that stand beside a password or a user and stay.
- **Comments** are all taken out. No macro needs them, and they say who wrote what, for whom and when, in words that no check can be sure about.
- **Numbers** of 100 and more, and numbers with decimals, count as amounts. One that also stands in a cell gets the new number of that cell. Any other becomes another number, in the same order, so that limits still come one after the other. Only numbers of cells can change places, because each cell moves on its own, and the report lists the lines where they do. These stay, and the report lists their lines: rows, columns, colours, sizes, loops, sizes of arrays, search patterns, numbers for functions of Windows, error numbers, limits of Excel, years, dates that are no birthday, rates below 2, and numbers that a cell still shows. Whole numbers below 100 stay and are only counted, unless a word like price or salary stands in front of them.
- **Forms** (UserForms) are taken out. An empty class with the same name stays, so that the other macros still start. Buttons become plain shapes with the same text and the same macro, both cleaned. One that starts a macro of another file loses it, and the report counts these.

`--macros remove` takes the macros out and writes an `.xlsx` file.

The results were read with olevba and loaded in LibreOffice. **They were not opened in Excel itself.** Open the copy, choose Debug and Compile in the editor, and try the macros you need.

### Videos

```bash
anonymizit meeting.mov -o out/meeting-clean.mp4 --name "Boreal Freight Demo Inc." --logo logo.png --review private/
```

It takes MP4, MOV, M4V, MKV, WebM and AVI, and always writes MP4. Then watch the result once and fix what you see:

- **A face, a logo or a sign it missed:** `--cover 900,40,200,120@0:05-0:12` covers that part of the picture for that time. Percentages work too.
- **A name somebody says:** `--silence 0:12-0:15` takes the sound out there. Only needed with `--voice mask`.
- **Spots it was not sure about:** `possible-faces.html` in the review folder shows them, each with the text to paste after `--cover`.

The voice has three modes, picked on each run:

| `--voice` | What you hear | How well it hides somebody |
|---|---|---|
| `mute` (default) | Nothing | Fully |
| `mask` | The same words at the same moments, in a changed voice | Weakly. People who know the voice can recognize it, and the change can partly be undone |
| `full` | A new voice | Not built yet |

From Python:

```python
from anonymizit import anonymize

result = anonymize("contract.docx", "clean.docx", known_names=["Boreal Freight Demo Inc. | Boreal"], hide_details=True)
print(result.report.as_text())
```

| Setting | Command | Default |
|---|---|---|
| `known_names` | `--name`, `--known` | none |
| `hide_details` | `--keep-details` turns it off | on |
| `text`: `label`, `remove` or `box` | `--text` | `label` |
| `keep_pictures` | `--keep-picture` | none |
| `review_folder` | `--review` | none |
| `gaps`: `compared` or `all` | `--gaps` | `compared` |
| `macros`: `clean` or `remove` | `--macros` | `clean` |
| `voice`: `mute` or `mask` | `--voice` | `mute` |
| `faces`: `blur` or `box` | `--faces` | `blur` |
| `logos` | `--logo` | none |
| `cover` | `--cover` | none |
| `silence` | `--silence` | none |
| `find_names` | `--no-models` turns it off | on when installed |

## How well it works

Measured on invented English and French files, with one customer name on the list. The first column is the honest one: 102 Word, PowerPoint and PDF files with names, titles, number styles and sentences the rules had never seen.

| | New files, first try | Known test files, after fixing what was missed |
|---|---|---|
| Planted values | 2,075 | 2,610 |
| Missed | 141 (7%) | 5 (0.2%) |
| People | 0 of 201 | 0 |
| Amounts, dates, emails, phones | 0 of 739 | 0 |
| Companies | 1 of 204 | 4 |
| Job titles | 86 of 315 | 0 |
| Percentages | 19 of 152 | 0 |
| Contract and file numbers | 19 of 121 | 0 |
| Street addresses | 9 of 97 | 1 |
| Headcounts | 7 of 56 | 0 |

The 141 were spread out: 80 of the 102 files had at least one. The missed company names were listed for review. Both columns are from before GLiNER was added. Real documents are messier than invented ones, so try some of yours before you rely on it.

GLiNER was then measured on 60 other new files, in both languages, with many job titles and with company names made of ordinary words. Nothing was on the list of names:

| | Without GLiNER | With GLiNER |
|---|---|---|
| Planted values missed | 76 of 888 (9%) | 14 of 888 (2%) |
| Job titles | 70 of 395 | 14 of 395 |
| Companies | 6 of 120 | 0 of 120 |
| Ordinary sentences that lost a word | 10 of 240 | 35 of 240 |

So it leaves much less behind, and it also takes some words that were nobody's title, such as "operator panel" or "analyst report". The sentences in this test were chosen to be hard in that way. In a workbook, GLiNER only reads cells, headers and messages of five words or more. Leave out `titles` when that matters more to you than a missed title. Run `python tests/measure.py roles 20 docx pptx pdf --no-list` to repeat it.

Workbooks were measured on invented files of 29 kinds, from pay lists and cap tables to loans and bids, in English and French, written by somebody who had not seen the code. The first column is again the honest one.

| | 87 new files, first try | 87 more of the same kinds, after fixing what was missed |
|---|---|---|
| Files refused by mistake | 6 | 2 |
| Gaps that stayed exact | 642 of 834 | 856 of 873 |
| Gaps off by a cent or two, from rounding | 45 | 13 |
| Names that stayed | 12 of 956 | 5 of 1,005 |
| Amounts that stayed real | 16 of 1,987 | 18 of 2,042 |
| Ordinary words replaced | 39 of 1,529 | 0 of 1,601 |

Every gap that was not exact was named in the report. The results were worked out again with LibreOffice, not with Excel itself.

What both sets showed was fixed since, so neither is new any more: none of the 174 files is refused now, and no name on them is left.

Videos were measured on invented films, frame by frame: people who walk, turn and pass behind a post, video calls with names under the faces, and screen recordings that scroll. Each number counts one thing in one frame.

| | 15 new films, first try | 15 more films, after fixing what was missed |
|---|---|---|
| Faces | 20 of 3,512 missed | 8 of 3,299 missed |
| Names and amounts on the screen | 201 of 18,130 missed | 2 of 18,138 missed |
| Logos shown with `--logo` | 0 of 500 missed | 0 of 500 missed |

The missed faces were small, dark and seen from the side. **The people in these films are drawn, so these numbers say little about real faces.** The authors of the face model report an average precision of 87.5% to 93.5% on a public photo test (WIDER FACE), one picture at a time. Following faces from frame to frame closes many of those gaps, but not all.

No tool finds everything. A person has to look at each result before it is shared.

## Limits

- **Names made of ordinary words** ("Mistral Énergie", "Silver Lake") can be missed when they are not on your list. They show up in `possible-names.txt`.
- **Pictures inside a scan:** marks in the top and bottom margins are covered. Logos and faces elsewhere in a scan or photo are not recognized yet, and the report says to look.
- **Course numbers** like DRT1234 are references, not names. `--keep-details` leaves one only when the file, or an earlier one of the same run, calls it a course, as in "cours DRT 1234" or "Prerequisites: DRT 1234". So name the course outline first: a number that was taken for a company in one file stays one in the next. Any other can be taken for a company, and then it goes, because "NKRT360" looks the same. So does "LOG 2010", written apart, because it looks like a year. In a list after "cours", only numbers with the same letters as the first one stay.
- **What the text tells:** "the largest port on the East Coast" still points to somebody. Hiding the industry is planned and has no code yet.
- **Labels keep patterns:** a reader can still see that one company appears ten times.
- **How long a name was in a PDF:** boxes are rounded to half a letter size, and the rest of the line is set again around them, so many names fit. A line that was stretched to the margin therefore gets ordinary spaces and ends a little earlier.
- **A name that something cut in two** ("Trem blay") is found, but not when one of the halves is an everyday word ("Des jardins"), because ordinary sentences would lose words.
- **Text in white letters,** or in letters too small to see, is cleaned like the rest, but it stays. Only text that is marked as hidden goes.
- **Text on a slope in a PDF,** like a stamp across the page, is taken out without a box. If other words follow it on the same slope, the gap shows how long it was.
- **Hidden slides** stay in PowerPoint files. Their text is cleaned like the rest, and the report says how many there are.
- **Codes:** QR codes and the usual barcodes are found. Rarer ones, like Data Matrix and Aztec, are not looked for.
- **PDF:** digital signatures, handwriting on top of a page, bookmark actions and accessibility tags are dropped. A page that cannot be edited safely becomes a picture, and the report names it.
- **Refused with a message:** password-protected files, macros and ActiveX in Word and PowerPoint, video or sound inside a document, XFA forms, text in letters it cannot read, Word, PowerPoint and Excel files with more than 40 MB of text inside, and other file types.
- **Languages:** English and French only.

### Limits of workbooks

- **Taken out:** slicers, timelines, comments, links to other files, scenarios, queries, and the notes that Excel keeps about earlier versions. A formula that reads another file becomes the value it showed. A rule or a named value that does is gone, and the report counts those.
- **Refused with a message:** `.xlsb`, templates, OpenDocument and Numbers files. Save them as `.xlsx`, or as `.xlsm` when they have macros. Also workbooks with a sheet of Excel 4 macros or a dialog sheet. So are macros that are damaged or hold more than 4 MB of text.
- **Old workbooks (`.xls`):**
  - Macros are taken out, and the report says so. A cell that used a function of a macro keeps the result it showed.
  - Colours, charts, shapes and widths can look a little different, because LibreOffice wrote them anew. A chart that it cannot read is gone, and the report counts those. A sheet that was only a chart becomes an ordinary sheet with a chart on it. A picture that stands in another file is not opened: it is gone, and the report counts those. So is a drawing whose parts do not add up. Pictures like WMF and EMF, which can hold more files, are always covered.
  - Formulas that LibreOffice cannot read become the value they showed. The report lists them, and also the formulas that show something else there than in the old file. Formulas with the time, a random number or another file in them, and what builds on these, are not compared.
  - Rules for colours, rules for what may be typed and named values that LibreOffice cannot read are gone, and the report counts them. That includes the bars and scales of colours that newer versions of Excel can save in these files.
  - Files that somebody put into the workbook, like a Word document, are taken out. Their picture on the sheet is covered like any other.
  - When many whole rows have a colour or format of their own, only the cells that hold something keep it.
  - Refused: files that are encrypted with a password, which Excel also does when only the structure has one, macro sheets of Excel 4, files from Excel 95 or older, web pages or lists that are only called `.xls`, and files where formulas or links fill more than a million cells by themselves. An `.xlsx` file that is called `.xls` is read as what it is.
- **Amounts inside formulas,** like `=B2+5000` or `=IF(C2>100000,...)`, stay, because formulas are not changed. So do amounts in rules for colours and in lists to choose from. The report says where.
- **A price that a gap hangs on:** twelve counted at one price, less ten in the books at the same price, only stays exact when the price stays real. Then the quantities move instead, and the report lists the price.
- **Typed results of another kind,** like hours × price less a discount, are not recognized. They move on their own, no longer fit, and a careful reader could use them to work out real amounts. Read tables without formulas with that in mind.
- **Lists to choose from** that get longer than Excel allows (255 characters) with their labels are taken out.
- **Results that cannot move:** when all the gaps around a result are exact, the result is the real one. The report lists these.
- **Round numbers:** amounts in round thousands move by round thousands, so fewer shifts are possible. Do not share many cleaned versions of one workbook: together they say more than one.
- **Labels in a sheet with one name to a cell** are found by the head of the column, like "Client" or "Fournisseur". Under a head nobody expects, a name of ordinary words can stay.
- **Pivot tables that are taken out,** with their numbers left as cells: those with a source outside the workbook, in a data model or in several ranges, with calculated items, with numbers shown as a running total, a rank or a difference, with dates grouped by hours or by a number of days, and very large ones. The same happens when two items get the same label, when amounts were grouped into ranges and moved to another range, when a slicer hides something that the pivot table itself does not show, when only sorting could keep the lines in their places and the new names or numbers sort in another way, and with `--text remove` or `--text box`.
- **Pivot tables that stay** lose a few things: special formats for single parts of them, rules for colours that belong to a field, and the link to a pivot chart, which becomes an ordinary chart on the same cells. A filter like "the best ten" or "more than 50,000" becomes a plain choice of the same items. Typed numbers in a calculated field stay, and the report says so for each one other than 0, 1 and 100. A formula with `GETPIVOTDATA` that names an item the table does not have becomes the value it showed.
- **The order of a pivot table** stays, also when Excel refreshes it, because formulas and charts beside it read a place and not a name. A pivot table that sorts its items only goes on sorting when the new names and numbers give the same order. Otherwise it is left as it stands, and the report says so. Lines in the order of the old alphabet still show which name came first.
- **Counts in a pivot table** are real, because the number of rows does not change.
- **Pivot tables were tested with LibreOffice,** which refreshed them to the same numbers, and against the published rules of the file format. They were not opened in Excel itself.
- **Functions:** about 100 are worked out here. Cells with other functions are left empty until Excel opens the file, and the report counts them.

### Limits of macros

- **Taken out, and in the report:** forms with their fields and pictures, ActiveX controls, lists and tick boxes on sheets, buttons in the ribbon, digital signatures, the password of the project, and references to other workbooks or to libraries that are not on a short list of common ones. Lines that use a form or a control are listed, and they do nothing useful any more.
- **Names nobody listed** are harder to find in code than in a sentence. Put the names you know on your list. Without the language models, a macro called `CopyDupuisSheet` keeps its name when nobody listed Dupuis.
- **Short names and first words** inside the name of a macro, like the 3M of `Import3M` or the L'Oreal of `LOrealTotal`, are found between capitals, digits and underscores. They are not found in `import3mtotal`, and not when the first word is an everyday word or shorter than four letters. Put such a word on your list as a name of its own.
- **Passwords and users that nothing points to** stay, like `x = "maple"` when no word in the line says what it is. So does a password of one or two signs, like `!!`, that only stands near such a word.
- **Names in the writing of another program,** like `Bor%C3%A9al` or `Bor&eacute;al`, are found in the usual ways to write them, and the whole text around them gets one label.
- **A name in pieces** is found when the pieces stand together, like `"Bor" & "eal"`, `Chr(66) & "oreal"` or `Array("Bor", "eal")`. It is not found when the pieces are kept in different lines, or worked out while the macro runs. Long rows of letters and digits that nobody can read are replaced as a whole.
- **Numbers** are judged by the words around them. A limit in a loop or a size can be changed by mistake, two limits close to those of a cell can get decimals, and an amount below 100, or one that looks like a year or a row, can stay. Colours and codes written like `&HFF00` stay too.
- **Two spellings of one name** read the same afterwards. A macro that needs them to differ, like a list that takes each name once, can stop.
- **What the code does** stays. A formula for a price or a bonus still shows how it is worked out, with other amounts.
- **Texts for other programs,** like columns of a database or keys in a settings file, can get a label and then no longer match.

### Limits of videos

- **Faces:** very small, very dark or half hidden faces can be missed. A face seen from behind is not looked for, but one that turns away stays covered for a second and a half.
- **Logos:** only the ones you show with `--logo` are found, and names written in letters. There is no general logo finder yet.
- **Everything else in the picture stays:** clothes, tattoos, number plates without a match, the room, the street.
- **Text that shows for a blink:** what stays less than about a third of a second, while the rest of the picture moves too, can be missed. So can a name in a single picture of a very fast scroll.
- **Lip movements** are blurred with the face, but the rest of somebody's body language is not.
- **Speed:** about eight times the length of the film on a computer with four cores, more when a lot of text moves. There is no use of a graphics card yet.
- **HDR and 10-bit** films come out in normal colours, and a film with several sound tracks keeps the first one.

To change something, read [CONTRIBUTING.md](CONTRIBUTING.md) first.

## Check it yourself

```bash
pip install -e ".[names,titles,ocr,video,voice,dev]" -c tests/constraints.txt
python -m spacy download en_core_web_md
python -m spacy download fr_core_news_md
python -m anonymizit.download
pytest
```

`tests/constraints.txt` holds the exact versions the expected results were made with. Without the models or LibreOffice, some tests are skipped, and pytest says so. `tests/documents` has no `.xls` file, because its result depends a little on the version of LibreOffice. `tests/test_xls.py` makes its own. The same tests run on GitHub for every pull request, on Linux, and on a Mac when GitHub has one free.

**The test documents.** `tests/documents` holds files of every type that is read in its own way: contracts, slides, workbooks, reports, scans, photos, notes and videos, in English and French, and a few with nothing to hide. For each one the tests check four things:

- **Accuracy:** nothing that was hidden before can be found in the result, and no ordinary sentence is touched that was left alone before.
- **Same result every time:** a second run, in another process, gives the same file, byte for byte. The voice mask is the exception: it is random on purpose.
- **No regression:** the text of the result is the one in `tests/documents/expected`.
- **No more covered than before,** for scans, pictures and videos.

When a change makes a result different on purpose, run `python tests/documents.py accept`, read the difference in git, and commit it with the change.

**How much is missed.** These make new files each time and count, so they take longer:

```bash
python tests/measure.py unseen 20
python tests/measure_sheets.py 5
python tests/measure_video.py 0 4
```

All test files are invented by `tests/corpus.py`, `tests/workbooks.py` and `tests/films.py`. The people in the films are drawn, so nobody real is in this repository.

## Licence

Apache-2.0. The libraries it uses have their own licences, listed in [docs/licences.md](docs/licences.md). None of them is under the AGPL. The ready-made video package contains two GPL parts, which matters when you pass on a product with it inside: the same page explains it.
