# Licences of what anonymizit uses

One item is copied into this repository: the face model, with its licence beside it. `pip` installs every other item from its own project, except LibreOffice, which is a separate program.

| Library | What for | Licence |
|---|---|---|
| lxml | Word, PowerPoint and Excel parts | BSD-3-Clause |
| pikepdf (with qpdf) | Rewriting PDFs | MPL-2.0 (qpdf: Apache-2.0) |
| pypdfium2 (with PDFium) | Drawing and reading PDF pages | Apache-2.0 or BSD-3-Clause |
| pdfminer.six | Finding each letter in a PDF | MIT |
| fontTools | Building PDF fonts again without the letters of removed names | MIT |
| Pillow | Pictures | MIT-CMU |
| NumPy | Pictures | BSD-3-Clause |
| Presidio Analyzer | Running the name models | MIT |
| spaCy | Name models | MIT |
| en_core_web_md | English model | MIT |
| fr_core_news_md | French model | LGPL-LR |
| GLiNER, `gliner_multi_pii-v1` | Model for job titles, people, companies and cities | Apache-2.0, see below |
| tokenizers | Cutting text into pieces for GLiNER. It brings huggingface_hub and hf-xet (Apache-2.0) and fsspec (BSD-3-Clause), which are not used here | Apache-2.0 |
| RapidOCR (with PaddleOCR models) | Reading scans | Apache-2.0 |
| ONNX Runtime | Running the OCR, face and GLiNER models | MIT |
| CenterFace, `src/anonymizit/models/centerface.onnx` | Finding faces | MIT, as published with [deface](https://github.com/ORB-HD/deface) |
| OpenCV | Following faces and text from frame to frame, finding QR codes | Apache-2.0, but see below |
| PyAV | Reading and writing videos | BSD-3-Clause, but see below |
| LibreOffice | Reading `.xls` files | MPL-2.0 |
| pyworld (with WORLD) | The voice mask | MIT (WORLD: BSD-3-Clause) |

The French model has a licence for language resources (LGPL-LR). Using it is free, also at work. If you pass on a changed copy of the model itself, you share that copy under the same licence. Check this with a lawyer before you bundle the model in a product.

**Video and the GPL.** PyAV's own code is BSD-3-Clause. The ready-made package `pip` installs also contains FFmpeg with x264 and x265, which are under the GPL-2.0 or later. Using it is free, also at work, and it does not change the licence of your own code on your own computer. If you pass on a product with that package inside, the GPL applies to what you pass on: build PyAV against an FFmpeg without those two, or ask a lawyer. H.264 can also be covered by patents in some countries.

**OpenCV and the LGPL.** The ready-made package `pip` installs also contains FFmpeg, under the LGPL-2.1. Using it is free, also at work. If you pass on a product with that package inside, the LGPL applies to that part.

**The face model.** Its licence is MIT. Its project page gives results on WIDER FACE, a public set of photos, and does not say which photos it was trained on.

**The GLiNER model.** It is not in this repository: `python -m anonymizit.download` fetches it. [Its page](https://huggingface.co/urchade/gliner_multi_pii-v1) gives Apache-2.0 and says that it was tuned on made-up texts, from `urchade/gliner_multi-v2.1`. The file comes from [onnx-community](https://huggingface.co/onnx-community/gliner_multi_pii-v1), which publishes the same model for ONNX Runtime and names no licence of its own.

Two packages carry parts under other terms, which do not reach your own code: Shapely (used by RapidOCR) includes GEOS under the LGPL-2.1, and pikepdf's ready-made builds include GCC runtime files under the GPL-3.0 with the GCC Runtime Library Exception.

This list was read from the installed packages on December 22, 2026, and GLiNER and tokenizers were added on December 23.
