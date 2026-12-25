# Limitations

This page covers documents, scans and images. [Spreadsheets](spreadsheets.md#limitations) and [videos](videos.md#limitations) have their own lists.

The final check makes sure that nothing that was *found* is still in the result. In documents with real text, it also makes sure that nothing looks like an email address or a phone number. It can't know about a name that was never found, so you still need to read the result.

## Text

- **Languages:** English and French only.
- **Names made of everyday words,** like "Mistral Énergie" or "Silver Lake", can be missed if they aren't on your list. They usually show up in `possible-names.txt`.
- **Context can identify someone.** "The largest port on the East Coast" still points to one company.
- **Labels show patterns.** A reader can still see that the same company appears ten times.
- **Spelling variants:** listed names are also found in capitals, without accents, with a space between every letter, or split across two lines. A name that's broken in two, like "Trem blay", is found unless one half is an everyday word, as in "Des jardins".
- **White or tiny text** is anonymized like the rest, but it stays in the file. Only text that's marked as hidden is removed.

### Course numbers

A course number, like DRT1234, "CS 101" or 420-KB1-LG, gets the label REFERENCE, whatever the sentence around it says. With `--keep courses` or `--keep-details`, one stays only if the document calls it a course, as in "cours DRT 1234", "course number (DRT1234)" or "Prerequisites: DRT 1234". Any other one that was found is still replaced, because a company called "NKRT360" looks just the same.

- A company with such a name also gets the label REFERENCE, unless the document shows what it is, as in "NKRT360 Inc." or "our supplier NKRT360". It's hidden either way.
- "LOG 2010", with a space, can be taken for LOG and the year 2010. Beside "LOG 3210" it's a course.
- The title of a course is made of everyday words. It can stay, or go as a REFERENCE. In a sentence that says nothing about courses, a title like "Signals and Systems" can still be labelled as a company or a job title.
- Short or unusual codes, like "SIS 3" or "M 408C", can keep their letters.
- Letters that stand alone, like DRT in "the DRT program", can still be labelled as a company, also in front of a number.
- In a list after "cours", only the numbers with the same letters as the first one stay.

## Logos, signatures and charts

- **Drawn logos and signatures** can stay if they're made of lines and shapes instead of being an image. The report says where to look.
- **Charts in Word and PowerPoint** keep their proportions, so someone who knows the real numbers may recognize them.

## PDF

- **Length of names:** the width of each box is rounded, so several names could fit, but it still shows roughly how long the name was. Justified lines end a little earlier than before.
- **Slanted text,** such as a stamp across the page, is removed without a box. If more words follow on the same line, the gap shows how long it was.
- **Removed:** digital signatures, handwriting added on top of a page, bookmark actions and accessibility tags.
- **Pages that can't be edited safely** become images. The report lists them.

## Word and PowerPoint

- **Hidden slides** stay in the file. Their text is anonymized, and the report says how many there are.

## Scans and images

- **Logos and faces** aren't detected, except for marks in the top and bottom margins of a scan, which are covered. The report reminds you to look.
- **Rare codes,** such as Data Matrix and Aztec, aren't detected. QR codes and common barcodes are.

## Refused files

Anonymizit stops with a message when it can't be sure of the result:

- password-protected files
- Word and PowerPoint files with macros or ActiveX
- documents with video or sound inside
- PDFs with XFA forms, or with text it can't decode
- Word, PowerPoint and Excel files with more than 40 MB of text
- any other file type
