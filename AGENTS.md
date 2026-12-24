# For coding agents

Follow [CONTRIBUTING.md](CONTRIBUTING.md), all of it. In short: raise a pull request once the work is ready to merge, stay with it, answer every review thread, resolve each one when it is fixed, and merge it yourself once every check and review is green.

If you cannot do a step, such as resolving a thread or merging, say which one and stop there. Do not go around a rule or a check.

- **Set up:** `pip install -e ".[names,titles,ocr,video,voice,dev]" -c tests/constraints.txt`, then the language models and `python -m anonymizit.download` as in the README. Without them many tests are skipped, and skipped is not passed.
- **Test:** `pytest`. For one type: `pytest tests/test_documents.py -k pdf`.
- **Lint:** `ruff check .`

## Where things are

- `src/anonymizit/cli.py` and `pipeline.py`: the command, and one file from start to end.
- `src/anonymizit/engines/`: one file per type, `office.py`, `sheet.py`, `pdf.py`, `image.py`, `text.py`, `video.py`.
  - `ooxml.py` opens Word, PowerPoint and Excel files and keeps only the kinds of parts on its list. `office_hidden.py` takes out what no reader sees. `format_words.py` lists the words of the file format, which are never names.
  - `pdf_read.py` finds out which instruction draws each letter, `pdf_text.py` writes the page without some of them, `pdf_fonts.py` builds the fonts without theirs, `pdf_hidden.py` takes out what is behind the pages and looks at the result.
  - `sheet_read.py` reads a workbook, `sheet_hidden.py` takes out what is behind the cells, `sheet_text.py` writes names and formulas, `sheet_charts.py` the copies of cells inside charts.
  - `sheet_pivots.py` takes the pivot tables out, turns their cells into formulas over the source while the numbers move, and writes new ones from the cleaned cells.
- `src/anonymizit/sheets/`: the numbers of a workbook. It knows nothing about files.
  - `formula.py` reads a formula, `book.py` and `functions.py` work it out, `follow.py` says by how much a cell moves when a typed number moves.
  - `pivot.py` says which lines of its source each cell of a pivot table stands for. `order.py` keeps its lines where they are when Excel sorts it again.
  - `infer.py` finds totals and differences that somebody typed. `plan.py` picks the gaps that stay and the numbers that move, and `shifts.py` solves that with fractions.
- `src/anonymizit/finders/`: what has to go. `engine.py` reads the whole document before it answers. `cells.py` is for the cells of a workbook, where no sentence helps. `gliner.py` asks the GLiNER model, which `download.py` fetches.
- `src/anonymizit/spelling.py`: finds a known name that is written another way. `codes.py`: QR codes and barcodes.
- `src/anonymizit/screen.py`, `faces.py`, `tracks.py`, `sound.py`: the parts of the video engine.
- `tests/test_leaks.py` and `tests/test_sheet_leaks.py`: every leak that was found once. A new one gets a test here with its fix.
- `tests/pivot_files.py`: makes workbooks with pivot tables the way Excel writes them, and works out what they show with its own code.
- `tests/documents.py`: makes the test documents and accepts new results.
