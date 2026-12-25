# Anonymizit

[![License: Apache 2.0](https://img.shields.io/badge/license-Apache--2.0-blue.svg)](LICENSE)
[![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-blue.svg)](pyproject.toml)

Anonymizit removes names, contact details, amounts and other identifying information from documents, spreadsheets and videos. It runs entirely on your own computer: no account, no API key, and nothing is ever uploaded.

It works with files in English and French.

```console
$ cat notes.txt
Boreal Freight signed the renewal on March 4, 2024.
The new price is $48,500 a year, up 12%.
Call Paul Tremblay at 514-555-0142 or paul@borealfreight.example with questions.

$ anonymizit notes.txt -o clean.txt --name "Boreal Freight"

$ cat clean.txt
COMPANY_1 signed the renewal on DATE_1.
The new price is AMOUNT_1 a year, up PERCENT_1.
Call PERSON_1 at PHONE_1 or EMAIL_1 with questions.
```

> [!IMPORTANT]
> No tool catches everything. Always read the result yourself before you share it.

## Features

- **Two ways to use it:** a page in your browser with drag and drop, or the command line.
- **Many file types:** Word, PowerPoint, Excel, PDF, scans, images, text (`.txt` and `.md`) and video.
- **Consistent labels:** the same person or company gets the same label throughout a file, and across all the files in one run.
- **You choose what stays:** keep amounts, dates or other kinds of detail readable, or one exact value at a time.
- **Finds names you didn't list,** using local language models (spaCy, Presidio and GLiNER).
- **Spreadsheets that still work:** amounts are changed, but formulas, pivot tables and macros are kept.
- **Real removal in PDFs:** the text is deleted from the file, not just covered with a black box.
- **Hidden data removed:** authors, comments, tracked changes, hidden text, attachments and GPS positions.
- **Video support:** faces are blurred, names on screen are covered, and the sound is removed or the voice changed.
- **A final check:** each result is searched again before it's saved (for videos, a sample of the frames). If something that was found is still there, nothing is written.

## Installation

One command installs everything. You don't need Python first.

### Mac

You need macOS 14 or later.

1. Open **Terminal** (press Cmd + Space and type `Terminal`).
2. Paste this and press Enter:

   ```bash
   curl -fsSL https://raw.githubusercontent.com/npayette84/anonymizit/main/install.sh | bash
   ```

3. Press Enter when it asks whether to download the language models.
4. If a window about command line developer tools opens, choose **Install**. They contain the C++ compiler.
5. Open a new Terminal window and type `anonymizit ui`.

### Linux

It works on 64-bit Debian, Ubuntu, Fedora and similar systems.

1. Open a terminal, paste this and press Enter. If it says that `curl` isn't there, run `sudo apt install curl` first (on Fedora, `sudo dnf install curl`).

   ```bash
   curl -fsSL https://raw.githubusercontent.com/npayette84/anonymizit/main/install.sh | bash
   ```

2. Press Enter when it asks whether to download the language models.
3. If there's no C++ compiler yet, type your password when it asks for it.
4. Open a new terminal and type `anonymizit ui`.

### Windows

You need 64-bit Windows 10 or 11.

1. Open **PowerShell** from the Start menu.
2. Paste this and press Enter:

   ```powershell
   powershell -ExecutionPolicy ByPass -c "irm https://raw.githubusercontent.com/npayette84/anonymizit/main/install.ps1 | iex"
   ```

3. Press Enter when it asks whether to download the language models.
4. If Windows asks whether the Visual C++ Redistributable from Microsoft may be installed, choose **Yes**. You only see this if it's missing.
5. Open a new PowerShell window and type `anonymizit ui`.

### What the script does

- **[uv](https://docs.astral.sh/uv/):** gets it if it's missing. It brings its own Python and keeps Anonymizit apart from your other programs.
- **Language models:** asks before it downloads them. It's about 670 MB, once, and they need about 1.5 GB of memory while they run. If you say no, Anonymizit still runs, but it only finds the names on your list and fixed patterns such as emails and phone numbers. The report tells you when that happens.
- **C++ compiler:** gets one if it's missing, on a Mac or Linux. Only the option that changes voices in videos needs it, so everything else is installed even without one. Windows doesn't need it.
- **The `anonymizit` command:** makes it available in new terminal windows.

**To update,** or to get the language models later, run the same command again. **To remove it,** run `uv tool uninstall anonymizit` and delete the folder `.cache/anonymizit` in your home folder.

To open old Excel files (`.xls`), you also need [LibreOffice](https://www.libreoffice.org).

<details>
<summary>Install it by hand</summary>

This is also the way to use Anonymizit [from Python](#from-python) or to change its code. You need Git and Python 3.11 or later.

```bash
git clone https://github.com/npayette84/anonymizit.git
cd anonymizit
python3 -m venv .venv
source .venv/bin/activate
pip install -e ".[names,titles,ocr,video]"
python -m spacy download en_core_web_md
python -m spacy download fr_core_news_md
python -m anonymizit.download
```

On Windows, use these instead of the third and fourth lines:

```powershell
py -m venv .venv
Set-ExecutionPolicy -Scope Process Bypass
.venv\Scripts\Activate.ps1
```

The last command downloads the GLiNER model (600 MB) to `~/.cache/anonymizit`. Set `ANONYMIZIT_MODELS` to use another folder.

The extras in the brackets are optional, so you can leave out what you don't need:

| Extra | What it adds |
|---|---|
| `names` | Finds names of people, companies and places that you didn't list |
| `titles` | Finds more job titles and company names, using GLiNER |
| `ocr` | Reads scans and images |
| `video` | Reads and writes videos |
| `voice` | Changes voices in videos. On a Mac or Linux it's compiled during installation, so you need a C++ compiler |

</details>

## Usage

### In your browser

```bash
anonymizit ui
```

This opens a page where you can drop files or whole folders, choose what to hide, and download the results one by one or as a ZIP file. You can then check possible names and covered images, change your choices and run it again. Results keep the names of their files and folders, so `contract.docx` becomes `contract-anonymizit.docx`. To hide those names too, check **Anonymize file and folder names** under **What to hide**.

The page runs on your computer and only your computer can open it. Your files aren't uploaded anywhere. Temporary copies are deleted when you close or reload the page, choose **Quit** or stop the command, so save your results first.

### On the command line

```bash
anonymizit contract.docx -o out/contract.docx --name "Boreal Freight Inc. | Boreal | BFI" --review private/
```

Here's how to get a good result:

1. **List the names you already know.** This helps more than anything else. Use `--name` for a single name, with other spellings after a `|`, or `--known names.txt` for a file with one name per line. Names are treated as companies unless the line starts with `person:`, `product:`, `place:` or `address:`.
2. **Read the report.** It's saved next to the result, as `contract.report.md`. It says what was replaced and what you should check, and it never contains the original values. Its own name is the name of your file, though.
3. **Check the review folder.** `possible-names.txt` lists words that might be names. Add the real ones to your list and run the command again. `pictures.html` shows the images that were covered, each with a code you can pass to `--keep-picture` if you want it back. This folder contains original content, so keep it private and delete it when you're done.

To anonymize several files or a whole folder, give a folder as the output:

```bash
anonymizit *.pdf -o out/ --known names.txt
anonymizit clients/ -o out/ --known names.txt
```

Each result keeps the name of its file, with `-anonymizit` added: `contract.pdf` becomes `contract-anonymizit.pdf`. Folders keep their names. The name of a file or a folder can also identify someone. Add `--anonymize-file-names` to get neutral names instead, such as `folder-1/document-1-anonymized.pdf`. The report warns you when it recognizes something it hid in the name of the file, but it can miss one, and it doesn't check the names of folders. If two results in a folder would get the same name, such as those of `contract.docx` and `contract.pdf`, the second one gets a number.

In a folder, files that Anonymizit can't read are skipped and listed, and so are results and review folders from earlier runs.

### What gets replaced

In Word, PowerPoint, Excel and text files, each value is replaced with a label. In PDFs, the text is deleted and a black box with the label takes its place. Scans and images get plain boxes.

| | By default | To change it |
|---|---|---|
| Names of people, companies, places and products | Replaced | `--keep-value` keeps one exact value |
| Emails, phone numbers, addresses, ID and card numbers | Replaced | `--keep-value` keeps one exact value |
| Job titles, amounts, percentages, dates, headcounts, reference numbers in documents | Replaced | `--keep` keeps one kind, `--keep-details` keeps them all |
| Amounts in spreadsheet cells | Changed to other amounts | `--keep cell-numbers` |
| Dates, percentages and rates in spreadsheet cells | **Not changed**, see [Spreadsheets](docs/spreadsheets.md) | |
| Images inside documents, such as logos | Covered | `--keep-picture CODE` |
| QR codes and barcodes | Covered | |
| Metadata, comments, tracked changes and hidden text | Removed | |
| Names of files and folders | **Not changed** | `--anonymize-file-names` replaces them |
| Hidden slides, sheets, rows and columns | Anonymized, but still in the file | |

For example, this keeps amounts and years readable and replaces everything else:

```bash
anonymizit contract.docx -o out/contract.docx --keep amounts --keep periods
```

[Choosing what stays](docs/choosing-what-stays.md) lists all the choices and what to watch out for.

### Options

| Option | What it does |
|---|---|
| `-o`, `--output` | Output file, or a folder if you give several files or a folder |
| `--name NAME`, `--known FILE` | Names that must always be replaced |
| `--keep KIND` | Keep one kind of detail, such as `amounts` or `dates` |
| `--keep-value VALUE` | Keep one exact value |
| `--keep-details` | Keep all details: job titles, amounts, dates, reference numbers and more |
| `--anonymize-file-names` | Give results and folders neutral names |
| `--text label\|remove\|box` | What to put in place of the text. The default is a label |
| `--review FOLDER` | Save possible names and covered images for you to check |
| `--keep-picture CODE` | Keep an image you've checked |
| `--no-models` | Use only your list and the built-in patterns |
| `--overwrite` | Replace an existing file that Anonymizit didn't create |

Run `anonymizit --help` for the full list. Spreadsheets and videos have a few options of their own, described in the pages below.

### From Python

This needs the install by hand.

```python
from anonymizit import anonymize

result = anonymize("contract.docx", "clean.docx", known_names=["Boreal Freight Inc. | Boreal"])
print(result.report.as_text())
```

Most options are available as keyword arguments, sometimes under another name: `hide_details=False` for `--keep-details`, `review_folder` for `--review`, and `find_names=False` for `--no-models`. [`settings.py`](src/anonymizit/settings.py) lists them all. Unlike the command, `anonymize()` replaces an existing output file without asking, and it doesn't save the report.

## How well does it work?

We tested it on 102 invented Word, PowerPoint and PDF files, in English and French, that contained 2,075 values to find. The customer's name was on the list. On the first try, before the GLiNER model was added, it missed 141 of them (7%). Most were job titles. It missed none of the 201 people, and none of the 739 amounts, dates, emails and phone numbers.

GLiNER finds a lot more. On 60 other invented files, with no list of names, it cut the misses from 76 to 14 out of 888. All 14 were job titles. It also replaces more ordinary words: 35 of 240 ordinary sentences lost one, up from 10.

Real documents are messier than invented ones, so try it on a few of your own before you rely on it. [Accuracy](docs/accuracy.md) has the full results, including spreadsheets and videos.

## Limitations

- **English and French only.**
- **Names made of everyday words,** like "Silver Lake", can be missed if they aren't on your list.
- **Context can still give someone away.** "The largest port on the East Coast" isn't a name, so it stays.
- **Logos and faces in scans and photos** aren't detected, and neither are logos or signatures drawn as shapes. Check these by eye.
- **Spreadsheets keep some real numbers,** including dates, percentages and rates. The report lists them.
- **Some files are refused,** such as password-protected ones. You get a message that says why.

[Limitations](docs/limitations.md) has the complete list for documents.

## Documentation

- [Choosing what stays](docs/choosing-what-stays.md): keeping some details readable
- [Spreadsheets](docs/spreadsheets.md): how amounts are changed, pivot tables, macros and old `.xls` files
- [Videos](docs/videos.md): faces, logos, text on screen and voices
- [Accuracy](docs/accuracy.md): what was tested and what was missed
- [Limitations](docs/limitations.md): what to look out for in documents
- [Testing](docs/testing.md): running the tests

## Roadmap

- Full voice replacement in videos
- Replacing descriptions that give away a company, such as its industry

## Contributing

Bug reports and pull requests are welcome. Please read [CONTRIBUTING.md](CONTRIBUTING.md) first. If you've found something that should have been hidden and wasn't, contact the repository owner privately instead of opening an issue. And please don't put real documents or real names in an issue.

## License

[Apache-2.0](LICENSE). The libraries and models that Anonymizit uses have their own licenses, listed in [docs/licences.md](docs/licences.md). If you plan to redistribute it with video support, read the part about FFmpeg and the GPL.
