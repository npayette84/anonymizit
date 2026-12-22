# Licences of what anonymizit uses

Nothing here is copied into this repository. `pip` installs each item from its own project.

| Library | What for | Licence |
|---|---|---|
| lxml | Word and PowerPoint parts | BSD-3-Clause |
| pikepdf (with qpdf) | Rewriting PDFs | MPL-2.0 (qpdf: Apache-2.0) |
| pypdfium2 (with PDFium) | Drawing and reading PDF pages | Apache-2.0 or BSD-3-Clause |
| pdfminer.six | Finding each letter in a PDF | MIT |
| Pillow | Pictures | MIT-CMU |
| NumPy | Pictures | BSD-3-Clause |
| Presidio Analyzer | Running the name models | MIT |
| spaCy | Name models | MIT |
| en_core_web_md | English model | MIT |
| fr_core_news_md | French model | LGPL-LR |
| RapidOCR (with PaddleOCR models) | Reading scans | Apache-2.0 |
| ONNX Runtime | Running the OCR models | MIT |

The French model has a licence for language resources (LGPL-LR). Using it is free, also at work. If you pass on a changed copy of the model itself, you share that copy under the same licence. Check this with a lawyer before you bundle the model in a product.

Two packages carry parts under other terms, which do not reach your own code: Shapely (used by RapidOCR) includes GEOS under the LGPL-2.1, and pikepdf's ready-made builds include GCC runtime files under the GPL-3.0 with the GCC Runtime Library Exception.

This list was read from the installed packages on December 22, 2026.
