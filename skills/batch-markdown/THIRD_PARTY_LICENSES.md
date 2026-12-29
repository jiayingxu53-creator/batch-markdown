# Third-Party Licenses & Commercial Compliance Notice

`batch-markdown` v3 is designed for **safe commercial and closed-source use** without copyleft (GPL/AGPL/LGPL) contamination.

## 1. Core & Embedded Commercial-Safe Dependencies (Permissive Only)

All packages listed in `requirements-commercial.txt` and embedded in `scripts/vendor/` use permissive open-source licenses:

| Package | Role | License | Commercial Safe? |
| :--- | :--- | :--- | :--- |
| `pypdf` *(vendored in `scripts/vendor/`)* | Lossless PDF embedded image & outline extraction | **BSD-3-Clause** | Yes |
| `pdfplumber` / `pdfminer.six` | Native PDF text, table & annotation extraction | **MIT** | Yes |
| `pypdfium2` | PDF page count, TOC, region crop & OCR rasterization | **Apache-2.0 / BSD-3-Clause** | Yes |
| `rapidocr-onnxruntime` | Local CPU Chinese + English OCR (`--ocr`) | **Apache-2.0** (`onnxruntime`: MIT, `opencv-python`: Apache-2.0) | Yes |
| `openpyxl` | Native `.xlsx`/`.xlsm` parser | **MIT** | Yes |
| `xlrd` | Native `.xls` parser | **BSD-3-Clause** | Yes |
| `python-pptx` | Native `.pptx` parser | **MIT** | Yes |
| `beautifulsoup4` / `markdownify` | Native HTML/MHTML parser | **MIT** | Yes |
| `lxml` | Fast XML/HTML parsing | **BSD-3-Clause** | Yes |
| `Pillow` | Image dimensions, EXIF & cropping | **MIT-CMU / HPND** | Yes |
| `olefile` | Native Outlook `.msg` OLE2 parser | **BSD-2-Clause** | Yes |
| `markitdown` | Multi-format fallback & optional audio | **MIT** | Yes |
| `requests` | Optional OpenAI-compatible Vision API client | **Apache-2.0** | Yes |
| `pywin32` *(Windows only)* | Local Word/Excel/PowerPoint/WPS COM bridge | **PSF-2.0** | Yes |
| `docling` *(optional `--profile full`)* | Deep-learning PDF layout/table engine (`--pdf-engine docling`) | **MIT** | Yes |

## 2. Intentionally Excluded Packages (Not Bundled / Not Imported by Default)

To avoid copyleft or commercial licensing risks, the following packages are **excluded** from `requirements-commercial.txt` and `scripts/vendor/`:

- **`PyMuPDF` (`fitz`)** — **AGPL-3.0 / Commercial**: Completely removed from `pdf_engine.py` and replaced with `pypdf` (BSD-3-Clause) + `pypdfium2` (Apache-2.0/BSD-3-Clause).
- **`extract-msg`** — **GPL-3.0**: Completely removed from `web_mail.py` and replaced with our native `olefile` (BSD-2-Clause) OLE2 parser + `markitdown` (MIT) fallback.
- **`py7zr`** — **LGPL-2.1-or-later**: Not bundled; `.7z` is only handled if the user installs `py7zr` externally on their own responsibility.
- **`rarfile` + `unrar`** — `unrar` is proprietary non-free: Not bundled.
- **`MinerU`** — Custom Apache-2.0 with enterprise MAU/revenue thresholds: Not bundled; `--pdf-engine mineru` only invokes an external user-installed CLI if explicitly requested.
- **`Pandoc`** — **GPL-2.0+**: Not bundled; only invoked as an external subprocess if the user separately installed `pandoc`.
