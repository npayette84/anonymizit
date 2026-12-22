# veilkit

Anonymize Word, PowerPoint, PDF, scanned and text files on your own computer. No account, no key, no cloud: once it is installed, it makes no network call.

This is the documents part of a larger plan. Spreadsheets, videos and voices come later. The name is a working name.

## What it does

| In the file | What happens |
|---|---|
| Names of people, companies, places and products, emails, phones, addresses, ID and card numbers | Always replaced |
| Job titles, amounts, percentages, dates, contract and file numbers, headcounts, any other number that could be traced | Replaced, unless you pass `--keep-details` |
| Logos and other pictures | Always covered. A harmless picture can be kept after a person looks at it |
| Author, comments, tracked changes, hidden text, attachments, links, GPS position and other hidden parts | Always removed |

Word, PowerPoint and text files get labels (`COMPANY_1`, `AMOUNT_3`). The same name gets the same label everywhere, also across files done in one command. In PDFs the text is deleted from the file and a black box with the label takes its place. Scanned pages get solid boxes.

The result is read again before it is written. If an original value can still be found, nothing is written and the command says why.

## Install

It needs Python 3.11 or newer. From this folder:

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -e ".[names,ocr]"
python -m spacy download en_core_web_md
python -m spacy download fr_core_news_md
```

`names` finds names nobody listed, and `ocr` reads scans and pictures. Without them, veilkit goes by your list and fixed patterns only, and says so in its report.

## Use

```bash
veilkit contract.docx -o out/contract-clean.docx --name "Boreal Freight Demo Inc. | Boreal | BFD" --review private/
```

1. **List the names you know.** This is the step that helps most. Use `--name` for one, or `--known names.txt` for a file with one name per line and its other spellings after `|`. Start a line with `person:`, `product:`, `place:` or `address:` when it is not a company.
2. **Read the report.** `contract-clean.report.md` sits beside the result and says what was replaced and what a person should look at. It never holds an original value.
3. **Look in the review folder.** `possible-names.txt` lists words that could still be names. Move the real ones to your list and run again. `pictures.html` shows the covered pictures with a code for each, for `--keep-picture CODE`. This folder shows originals, so keep it private and delete it afterwards.

Several files at once go to a folder: `veilkit *.pdf -o out/`. Results are named `document-1-anonymized.pdf`, because a file name can hold a name too.

From Python:

```python
from veilkit import anonymize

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

The missed company names were listed for review. Expect the first column on your own files, with job titles as the weakest spot. Real documents are messier than invented ones, so try some of yours before you rely on it.

No tool finds everything. A person has to look at each result before it is shared.

## Limits

- **Names made of ordinary words** ("Mistral Énergie", "Silver Lake") can be missed when they are not on your list. They show up in `possible-names.txt`.
- **Pictures inside a scan:** marks in the top and bottom margins are covered. Logos and faces elsewhere in a scan or photo are not recognized yet, and the report says to look.
- **What the text tells:** "the largest port on the East Coast" still points to somebody. Hiding the industry is planned and has no code yet.
- **Labels keep patterns:** a reader can still see that one company appears ten times, and how long a covered name was in a PDF.
- **PDF:** digital signatures, bookmark actions and accessibility tags are dropped. A page that cannot be edited safely becomes a picture, and the report names it.
- **Refused with a message:** password-protected files, macros, ActiveX, embedded video or sound, XFA forms, and other file types.
- **Languages:** English and French only.

## Check it yourself

```bash
pip install -e ".[dev]"
pytest
python tests/measure.py unseen 20
```

All test files are invented by `tests/corpus.py`.

## Licence

Apache-2.0. The libraries it uses have their own licences, listed in [docs/licences.md](docs/licences.md). None of them is under the GPL or AGPL.
