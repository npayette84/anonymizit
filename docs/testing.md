# Testing

Install everything, including the development tools and the language models:

```bash
pip install -e ".[names,titles,ocr,video,voice,dev]" -c tests/constraints.txt
python -m spacy download en_core_web_md
python -m spacy download fr_core_news_md
python -m anonymizit.download
```

Then run the tests and the linter:

```bash
pytest
ruff check .
```

`tests/constraints.txt` pins the versions that the expected results were made with. Without the models or LibreOffice, some tests are skipped, and pytest says so.

The same tests run on GitHub for every pull request, on Linux and, when one is available, on a Mac.

## Test documents

`tests/documents` has sample files of the main supported types, in English and French: contracts, slides, spreadsheets, reports, scans, photos, notes and videos. A few have nothing to hide. For each one, the tests check that:

- everything that was hidden before is still hidden, and ordinary sentences are still left alone
- the text of the result matches the one in `tests/documents/expected`
- a second run gives exactly the same file (except with the voice mask, which is random on purpose)
- scans, images and videos don't have more covered than before

If you change a result on purpose, run this, read the difference in git, and commit it with your change:

```bash
python tests/documents.py accept
```

There's no `.xls` file in that folder, because the result depends a little on the version of LibreOffice. `tests/test_xls.py` creates its own.

All test files are made by the scripts in `tests/`, mainly `corpus.py`, `workbooks.py` and `films.py`. They contain no real people, companies or documents.

To measure how much is missed, see [Accuracy](accuracy.md#running-the-measurements).
