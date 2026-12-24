# Choosing what stays

By default, Anonymizit replaces every detail it finds. You can keep some kinds of detail readable with `--keep`, and repeat it for more than one:

```bash
anonymizit contract.docx -o out/contract.docx --keep amounts --keep periods
```

| `--keep` | What stays readable |
|---|---|
| `job-titles` | Job titles |
| `amounts` | Amounts with a currency, such as $5,000 or 200 euros |
| `percentages` | Percentages and rates |
| `dates` | Full dates, such as March 4, 2024 |
| `periods` | Years, quarters and months, such as 2024 or Q3 2024 |
| `references` | Contract, file and invoice numbers |
| `courses` | Course numbers, when the document says they're courses |
| `counts` | Headcounts and similar counts, such as 240 employees |
| `numbers` | Other numbers of up to six digits |
| `cell-numbers` | Numbers in spreadsheet cells, charts and macros, which are changed otherwise |

`--keep-details` keeps all of these at once, including the unclear numbers described below. Apart from `cell-numbers`, the choices are about text. [Spreadsheets](spreadsheets.md) explains what happens to numbers in cells.

The report says what you chose to keep and how many different values stayed. It never shows the values.

## When it isn't clear what a number is

It's replaced. This way, keeping amounts doesn't reveal someone's account number.

- **Numbers that belong to someone** are replaced when a word like "account", "employee", "badge", "permit" or "SIN" comes before them or is in the heading above them. The same number is then replaced everywhere in the file. In a spreadsheet, such a heading counts for everything below it in that column, even in another table.
- **Codes** stay only with a word like "contract", "invoice" or "order" right before them, or in the heading above them, or if they start with something like `INV-` or `PO-`. In a spreadsheet, the heading counts until the first empty cell or other text. "File no.", "Case number" or "Reference" don't count when the same row has a heading like "Patient", "Client" or "Name". A code like `AB123456` on its own is replaced.
- **Dates of birth** are replaced when a word like "born" or "date of birth" comes before them or is in the heading above them. Dates of birth that a spreadsheet stores as real dates stay if you keep dates, and the report warns you.

These rules look at the words around a number, so they can miss one. With `--keep numbers` in particular, read the result carefully: a number with no telling word nearby stays, even if it's someone's.

If you keep job titles and don't use the language models, a job title can contain a name that nobody listed.

## Keeping one exact value

Names, emails, phone numbers, addresses and ID numbers can't be kept as a group. A company can be mistaken for a person, so keeping all companies could reveal people. You can keep them one value at a time instead:

```bash
anonymizit contract.docx -o out/contract.docx --keep-value "Phase 2" --keep-value "Quill Demo Inc."
```

- Write the value exactly as it is in the file, with the same capitals.
- A longer value that contains it is still replaced. `--keep-value Roy` keeps "Roy", but not "Marie Roy".
- This works for text. For a number in a spreadsheet cell, use `--keep cell-numbers`. A number that stands alone in quotes in a macro counts as one of those. Long account, invoice or phone numbers typed as numbers in a cell are always changed, unless you use `--keep-details`.
