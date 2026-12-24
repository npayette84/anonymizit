# Accuracy

All of these tests use invented files. Real files are messier, so try Anonymizit on some of your own before you rely on it.

In the tables, "first try" is the number to look at: those files were new, and nothing had been tuned for them. The other column shows the results after we fixed what the tests had found.

## Documents

102 Word, PowerPoint and PDF files in English and French, with one customer name on the list. These results are from before GLiNER was added.

| Missed | First try | After fixes, on known files |
|---|---|---|
| **All values** | **141 of 2,075 (7%)** | **5 of 2,610 (0.2%)** |
| People | 0 of 201 | 0 |
| Amounts, dates, emails, phone numbers | 0 of 739 | 0 |
| Companies | 1 of 204 | 4 |
| Job titles | 86 of 315 | 0 |
| Percentages | 19 of 152 | 0 |
| Contract and file numbers | 19 of 121 | 0 |
| Street addresses | 9 of 97 | 1 |
| Headcounts | 7 of 56 | 0 |

The misses were spread out: 80 of the 102 files had at least one. The company names that were missed did appear in the list of possible names to review.

## With and without GLiNER

60 other new files, in both languages, with many job titles and with company names made of everyday words. No names were listed.

| | Without GLiNER | With GLiNER |
|---|---|---|
| **All values missed** | **76 of 888 (9%)** | **14 of 888 (2%)** |
| Job titles missed | 70 of 395 | 14 of 395 |
| Companies missed | 6 of 120 | 0 of 120 |
| Ordinary sentences that lost a word | 10 of 240 | 35 of 240 |

GLiNER misses much less, but it also replaces some ordinary words, such as "operator panel" or "analyst report". The sentences in this test were chosen to be difficult in that way. If that bothers you more than a missed job title, leave out the `titles` extra.

In spreadsheets, GLiNER only reads text of five words or more.

A sentence takes a fraction of a second on a four-core computer, and a paragraph of 250 words takes about a second.

## Spreadsheets

29 kinds of spreadsheets, from pay lists and cap tables to loans and bids, in English and French. They were written by someone who hadn't seen the code.

| | First try, 87 files | After fixes, 87 more of the same kinds |
|---|---|---|
| Files refused by mistake | 6 | 2 |
| Differences that stayed exact | 642 of 834 | 856 of 873 |
| Differences off by a cent or two, from rounding | 45 | 13 |
| Names missed | 12 of 956 | 5 of 1,005 |
| Amounts that stayed real | 16 of 1,987 | 18 of 2,042 |
| Ordinary words replaced | 39 of 1,529 | 0 of 1,601 |

Every difference that wasn't exact was mentioned in the report. We've fixed the problems both sets showed: none of the 174 files is refused now, and no name is left in them. The results were recalculated with LibreOffice, not Excel.

## Videos

Invented videos, checked frame by frame: people who walk, turn and pass behind a post, video calls with names under the faces, and screen recordings that scroll. Each number counts one thing in one frame.

| Missed | First try, 15 videos | After fixes, 15 more videos |
|---|---|---|
| Faces | 20 of 3,512 | 8 of 3,299 |
| Names and amounts on screen | 201 of 18,130 | 2 of 18,138 |
| Logos provided with `--logo` | 0 of 500 | 0 of 500 |

The faces it missed were small, dark and seen from the side.

**The people in these videos are drawn, so the results say little about real faces.** The authors of the face model report an average precision between 87.5% and 93.5% on WIDER FACE, a public photo benchmark, one image at a time. Following faces from frame to frame helps with many of the misses, but not all of them.

## Running the measurements

Each script creates new files and counts what was missed, so they take a while:

```bash
python tests/measure.py unseen 20
python tests/measure.py roles 20 docx pptx pdf --no-list
python tests/measure_sheets.py 5
python tests/measure_video.py 0 4
```
