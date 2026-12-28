# Spreadsheets

```bash
anonymizit budget.xlsx -o out/budget.xlsx --name "Boreal Freight Inc." --review private/
```

Names are replaced with labels, as in any other file. Amounts are handled differently: each typed amount is changed to another amount, and formulas are left as they are, so the spreadsheet still works.

- [How amounts change](#how-amounts-change)
- [Pivot tables](#pivot-tables)
- [Macros](#macros)
- [Old Excel files (.xls)](#old-excel-files-xls)
- [Limitations](#limitations)

## How amounts change

The goal is a spreadsheet that still makes sense without showing the real numbers.

- **Differences stay exact.** If the spreadsheet compares budget with actual, or this year with last year, the difference between them is the same as in the original. Rules such as `=IF(D5>5000,"Over","OK")` give the same answer wherever possible.
- **Everything else changes:** the amounts themselves, and with them the totals, profits, balances and percentages calculated from them.
- **Some numbers aren't changed:** dates, years, percentages and rates that were typed in, and quantities or prices that amounts are multiplied by. The report lists where they are. Dates of birth are changed.
- **Numbers that identify someone are always replaced,** with `--keep-details` too: a social insurance or employee number of 10,000 or more gets another number of the same length, however the cell is formatted. Written like an amount, with a thousands separator or decimals, an insurance number needs nine digits. A filter that shows it is updated or taken out.
- **A list of clients continues after an empty row.** It ends where a new table with its own headings starts. If that isn't clear, the names are replaced, so a section title below such a list can become a label.
- **Typed results are recalculated.** If someone typed a total, a difference, a commission or a bank balance instead of using a formula, Anonymizit recognizes it and updates it to match the new amounts.

If you also want profits and balances to stay the same, use `--gaps all`. The real ones are then in the file, and the report says so.

### Scaling and large workbooks (`--numbers`)

By default (`--numbers shift`), Anonymizit moves amounts by adding shifts so differences stay exact. For accounting ledgers that need **debits equal to credits**, reconciliation zeros, or ratios to stay intact — or for very large `.xlsx`/`.xlsm` workbooks with more than 40 MB of XML — use `--numbers scale` (or `--numbers jitter` for independent per-cell multipliers):

```bash
anonymizit control-report.xlsx -o out/control-report.xlsx --numbers scale
```

- **`--numbers scale`:** multiplies every financial figure by one workbook-wide random factor, keeping `Debits == Credits`, subtotals, and ratios exact while streaming worksheet XML in 4 MB chunks.
- **`--numbers jitter`:** multiplies each financial figure by its own independent random factor (prevents ratio inference, while keeping formulas syntactically intact).
- **Automatic streaming fallback:** workbooks with more than 40 MB of XML are automatically cleaned in streaming mode with uniform scaling, and the report says so.
- **Sensitive IDs:** GL account numbers, employee IDs (`PersNo.`, `PIN`), and 4-digit company codes (`Co Code`) are pseudonymized 1-to-1 to same-length integers across all sheets so `VLOOKUP`/`INDEX-MATCH` joins stay intact.
- **IDs typed as numbers:** a whole number under a heading such as "SIN", "Phone", "Employee #" or "Invoice number" gets another number of the same length, the same one everywhere. Under the last three kinds of heading, numbers below 10,000 stay. Social insurance numbers are replaced with `--keep-details` too. An ID typed inside a formula stays, and the report names the cell.
- **Page headers and footers** are cleaned, and their page numbers, fonts and sizes stay.
- **Cached formula values:** streaming mode strips cached `<v>` results and `calcChain.xml` and sets `fullCalcOnLoad="1"` so Excel recalculates every formula on open without leaking original totals.
- **Pivot tables:** in this mode a pivot table keeps its layout and labels, but no numbers until it is refreshed: its hidden copy of the source is dropped, its cache keeps no number or date, and the numbers it shows on its sheet, totals and filters included, are taken out. Excel refreshes it when it opens the file, but a preview shows it empty, and Data > Refresh All may be needed a second time once Excel has calculated the formulas. A pivot table that reads from outside the workbook stays empty. A pivot table that groups numbers or dates, by years, quarters, months, days or ranges of numbers, or in groups that somebody made out of them, is taken out with its cache, and its cells stay as ordinary cells: labels without numbers, and without the names of groups that hold a number or a date. Refresh All does not fill such a pivot table in again: build it again in Excel. The report lists them by place.
- **Charts and text boxes:** streaming mode takes out their saved copies of cells. Excel reads the cells again when it opens the file. Until then, a preview or another program can show an empty chart.
- **Sheet names:** a name in the name of a sheet is replaced, also in the formulas, links, rules, charts and pivot tables that point to the sheet.
- **Numbers that stay:** streaming mode changes a whole number only when its heading or its format says it is an amount or an ID. The report lists the columns where numbers stayed for lack of either. A year, a period or a month in a heading says which amount it is: "Prior Year Revenue" moves like other amounts. Columns headed by a year, a period or a date alone, or whose heading says count, rate or the like, are not listed, unless their format says amount or a number under a year, a period or a date is too large for one or has decimals. When headings take several rows, "Revenue" below "Month" decides.
- **Streaming limits:** streaming keeps the same kinds of parts as the other mode, so comments, external links, slicers, custom XML, ink and printer settings are stripped and unreviewed images are covered as usual. Embedded data models (`xl/model/`) are refused, and macros in streaming mode require `--macros remove`.

> [!WARNING]
> The differences that stay exact are real numbers. Someone who knows one real amount in a table can use them to work out the others. When a difference is the same share of every amount, such as a 3% raise for everyone, the difference alone gives the amounts away. The report warns you about this. Uniform scaling (`--numbers scale`) has the same ratio tradeoff: knowing one real figure reveals the workbook scale factor.

## Pivot tables

With `--numbers shift`, pivot tables keep working. Excel stores a hidden copy of the source data inside each one, including rows that were deleted long ago. That copy is dropped, and a new pivot table is built from the anonymized cells with the same rows, columns and filters. Formulas that read from it, including `GETPIVOTDATA`, are updated too.

This only works if the pivot table is up to date. If its numbers don't match its source exactly, it's removed and its cells become ordinary cells. The report says which one and why. To avoid that, refresh all pivot tables and save the file before you start.

## Macros

```bash
anonymizit tool.xlsm -o out/tool.xlsm --name "Boreal Freight Inc." --review private/
```

Macros are kept by default, but they're never run. The code is read as text, cleaned and written to a new file. To remove the macros and get an `.xlsx` file, use `--macros remove`.

- **Names** get the same labels as in the cells, so `Worksheets("Boreal")` still finds its sheet. A macro, variable, module or sheet with a name in it, such as `ImportBorealBudget`, is renamed to something like `Name_1` everywhere it's used.
- **Passwords, keys, usernames, servers, folders and files** get labels too. You'll have to put yours back before the macros can open anything. The report lists the lines.
- **Comments** are all removed.
- **Numbers** of 100 or more, and numbers with decimals, are treated as amounts. Rates below 2, such as 0.15, stay. If a number also appears in a cell, it gets the cell's new value. Two such numbers can end up in a different order, and the report lists the lines to check. All other amounts get new values in the same order as before, so that limits still come one after the other. Row numbers, column numbers, colors, sizes, years and similar numbers stay, and the report lists them. Whole numbers below 100 stay, unless a word like "price" or "salary" comes before them.
- **Forms** (UserForms) are removed. An empty class with the same name takes their place so that the other macros still start. Buttons become plain shapes that run the same macro.

We checked the results with olevba and LibreOffice, **but not in Excel itself**. Open the copy in Excel, choose **Debug > Compile** in the macro editor, and try the macros you need.

## Old Excel files (.xls)

Files from Excel 97 to 2003 are saved as `.xlsx`. LibreOffice does the conversion, without running macros or opening other files. Every typed number and text is then compared with the original, and the new file is anonymized like any other spreadsheet.

The conversion uses a private temporary folder, which is deleted afterwards. If the process is killed or the power goes out, that folder can stay behind with a copy of your file in it. Look for a folder whose name starts with `anonymizit-` among your computer's temporary files, and delete it.

## Limitations

### General

- **Refused:** `.xlsb`, templates, OpenDocument and Numbers files. Save them as `.xlsx`, or `.xlsm` if they have macros. Files with Excel 4 macro sheets or dialog sheets, damaged macros, or more than 4 MB of macro text are refused too.
- **Hidden sheets, rows and columns** are anonymized like the rest, but they stay in the file.
- **Removed:** slicers, timelines, comments, links to other files, scenarios, queries, and Excel's notes about earlier versions. A formula that reads another file becomes the value it showed. Conditional formats and named ranges that read another file are removed and counted in the report.
- **Amounts inside formulas stay,** as in `=B2+5000` or `=IF(C2>100000,...)`. So do amounts in conditional formats and drop-down lists. The report says where they are.
- **Some prices stay real.** If a difference depends on a price, the price stays real and the quantities change instead. The report lists these prices.
- **Unusual typed results aren't recognized,** such as hours × price less a discount. They change on their own and no longer add up, and a careful reader could use them to work out real amounts. Take extra care with tables that have no formulas.
- **Some results can't change.** When every difference around a result is exact, the result is the real one. The report lists these.
- **Don't share several anonymized versions of the same spreadsheet.** Compared with each other, they reveal more than one does. This is especially true for round amounts, because they only move by round steps.
- **Columns of names** are recognized by their heading, such as "Client" or "Fournisseur". Under an unusual heading, a name made of everyday words can stay.
- **Drop-down lists** are removed if the labels make them longer than Excel's limit of 255 characters.
- **Functions:** about 100 are supported. Cells that use other functions are empty until Excel opens the file, and the report counts them.

### Pivot tables

- **These become ordinary cells:** pivot tables with an external source, a data model or several source ranges, calculated items, running totals, ranks or differences, dates grouped by hours or by a number of days, and very large ones. It also happens when:
  - two items get the same label
  - an amount moves into another group
  - a slicer hides something the pivot table doesn't show
  - only sorting could keep the rows in place, and the new names or numbers sort differently
  - you use `--text remove` or `--text box`
- **Some formatting is lost:** formats on single parts of the table, conditional formats tied to a field, and the link to a pivot chart, which becomes an ordinary chart. Filters such as "top 10" become a fixed selection of the same items.
- **Typed numbers in calculated fields stay.** The report lists them, except for 0, 1 and 100.
- **`GETPIVOTDATA` formulas** that ask for an item the table doesn't have become the value they showed.
- **The order of items stays the same,** so a table that was in alphabetical order still shows which name came first. If sorting again would change the order, sorting is turned off and the report says so.
- **Row counts are real,** because the number of rows doesn't change.
- **Not tested in Excel itself.** We refreshed them in LibreOffice, which gave the same numbers, and checked them against the published file format.

### Macros

- **Removed, and listed in the report:** forms with their fields and pictures, ActiveX controls, lists and checkboxes on sheets, ribbon buttons, digital signatures, the project password, and references to other workbooks or uncommon libraries. Code that uses a form or a control stays but no longer does anything useful.
- **Names you didn't list are harder to find in code** than in a sentence, so put the ones you know on your list. Without the language models, a macro called `CopyDupuisSheet` keeps its name unless Dupuis is on the list.
- **Short names inside a macro name,** like the 3M in `Import3M`, are found between capitals, digits and underscores, but not in `import3mtotal`. The first word of a longer name is found the same way, unless it's an everyday word or has fewer than four letters. Add such words to your list as names of their own.
- **Passwords and usernames with no clue nearby are missed,** such as `x = "maple"` when nothing on the line says what it is. A password of one or two characters can also be missed when it's only near a word like "password". The report lists messages next to a password or username that were left in.
- **Names split into pieces** are found when the pieces are together, as in `"Bor" & "eal"` or `Chr(66) & "oreal"`. They aren't found when the pieces are on different lines or put together while the macro runs.
- **Encoded names,** like `Bor%C3%A9al` or `Bor&eacute;al`, are found in the usual encodings, and the whole text around them gets one label. Long strings of random letters and digits are replaced entirely.
- **Numbers are judged by the words around them,** so mistakes happen. A loop limit can be changed by mistake, and an amount below 100, or one that looks like a year or a row number, can stay. So can numbers written like `&HFF00`.
- **Different spellings of one name become the same label.** A macro that needs them to be different can stop working.
- **The logic stays.** A formula for a price or a bonus still shows how it's calculated, with other amounts.
- **Text meant for other programs,** such as database columns or settings keys, can get a label and stop matching.

### Old .xls files

- **Macros are removed.** Cells that used a custom function keep the result they showed.
- **Some things look different:** colors, charts, shapes and column widths, because LibreOffice recreates them. A sheet that was only a chart becomes a normal sheet with a chart on it.
- **Some things are lost:** charts and drawings that LibreOffice can't read, linked images, embedded files such as Word documents, and conditional formats, validation rules and named ranges that LibreOffice can't read. That includes newer color bars and scales. The report counts them. WMF and EMF images are always covered.
- **Formulas that LibreOffice can't read** become the value they showed. The report lists them, along with formulas that now give another result. Formulas that use the time, random numbers or other files aren't compared.
- **Rows with their own format:** if there are many, only the cells with something in them keep it.
- **Refused:** encrypted files (Excel also encrypts a file when only its structure has a password), Excel 4 macro sheets, files from Excel 95 or older, web pages or lists saved as `.xls`, and files whose formulas or links fill more than a million cells.
