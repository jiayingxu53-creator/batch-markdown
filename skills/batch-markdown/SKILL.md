---
name: batch-markdown
description: >-
  Convert local files or folders containing PDF, Word (.docx/.docm/.dotx/.doc/.wps),
  Excel (.xlsx/.xlsm/.xltx/.xls/.xlsb/.et), PowerPoint (.pptx/.pptm/.ppsx/.ppt/.pps/.dps),
  OpenDocument (.odt/.ods/.odp), EPUB (.epub), RTF (.rtf), HTML/MHTML, Jupyter Notebooks
  (.ipynb), emails (.eml/.msg), mind maps (.xmind), SQLite databases (.db/.sqlite/.sqlite3),
  archives (.zip/.tar/.tar.gz/.tgz/.tar.bz2/.tar.xz/.gz/.bz2/.xz, optional .7z/.rar),
  calendar/contacts/feeds/subtitles (.ics/.vcf/.opml/.rss/.atom/.srt/.vtt/.ass/.lrc),
  code, plain text, images, and optional audio into near-lossless high-fidelity
  Markdown (.md) files while preserving directory structure, extracting embedded assets,
  recording source SHA256 & metadata, flagging fidelity risks, and generating _MANIFEST.md.
---

# Batch Markdown Converter (v3 Near-Lossless High-Fidelity)

Convert a **single file** or recursively convert a **local folder** into high-fidelity `.md` files via `scripts/batch_to_md.py` (backed by the modular `scripts/converters/` package). All embedded media and attachments are extracted losslessly to `_assets/` with byte-exact deduplication, and every conversion records YAML frontmatter (`source`, `source_sha256`, `source_bytes`, `format`, `converter`, `converted_at`, `risk_flags`, plus document metadata) and a full `_MANIFEST.md` audit report.

## Supported Formats & v3 Lossless Strategy

| Category | Extensions | Extraction Strategy |
| :--- | :--- | :--- |
| **Word (OOXML)** | `.docx`, `.docm`, `.dotx`, `.dotm` | Native OOXML parser: **OMML → LaTeX** math (`$...$`/`$$...$$`), Track Changes (`<ins>` / `~~del~~`), comments (`[^cN]`), footnotes/endnotes, headers/footers, ordered vs. unordered lists (`numbering.xml`), textboxes (`mc:AlternateContent` dedup), merged tables (HTML `<table>`), embedded charts (cached data tables), OLE attachments & `word/media/*` extracted to `_assets/`, core metadata |
| **Excel (OOXML & XLS)** | `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xls` | Native `openpyxl` (`.xlsx*`): formulas **and** cached values, number formats, hyperlinks, merged cells (HTML `<table>`), comments, hidden sheets/rows/cols, embedded images & cached chart data tables (`--max-rows`, default `5000`, `0` = unlimited). Native `xlrd` (`.xls`): hidden sheets, merged cells, comments, dates, booleans & errors |
| **PowerPoint (OOXML)** | `.pptx`, `.pptm`, `.ppsx`, `.potx` | Native `python-pptx` + ZIP parser: hidden slides, grouped shapes, run formatting & hyperlinks, merged tables (HTML `<table>`), native chart data tables, **SmartArt diagram text**, **slide comments**, speaker notes, unreferenced `ppt/media/*` & OLE embeddings |
| **Legacy Office / WPS** | `.doc`, `.wps`, `.dot`, `.ppt`, `.pps`, `.dps`, `.xlsb`, `.et` | Local Windows COM (`pywin32` Word/PowerPoint/Excel/WPS with clean `Quit()` teardown) → native v3 `.docx`/`.pptx`/`.xlsx` parser |
| **PDF** | `.pdf` | Tiered `--pdf-engine auto|native|docling|mineru|markitdown`. Default **`native`** (`pdfplumber` + `pypdfium2` + embedded `pypdf`, 100% MIT/BSD/Apache-2.0 commercial-safe): bookmarks/TOC, page-level reading order interleaving text & tables without duplication, exact lossless embedded images via `pypdf` (with `pypdfium2` crop fallback), annotations & hyperlinks, metadata, `pypdfium2` page-count & `scanned_pdf` fallback, optional `--ocr` / VLM transcription, and `markitdown` safety fallback |
| **OpenDocument** | `.odt`, `.ods`, `.odp` | Zero-dep native XML parsers: headings, lists, hyperlinks, merged tables (HTML `<table>`), formulas (`.ods`), footnotes, annotations, tracked changes, speaker notes (`.odp`), `Pictures/*` extraction & `meta.xml` |
| **EPUB & RTF** | `.epub`, `.rtf` | `.epub`: native OPF spine order + metadata + XHTML via HTML converter + internal image extraction. `.rtf`: optional Word/WPS COM → `.docx`, plus zero-dep pure-Python RTF parser (CJK codepages, `\uN` Unicode, tables & `\pict` PNG/JPEG extraction) |
| **Web** | `.html`, `.htm`, `.xhtml`, `.mhtml`, `.mht` | Native `BeautifulSoup` + `markdownify`: keeps `<nav>` by default (`--strip-nav` to drop), `<meta>` tags, base64 & local relative images extracted to `_assets/`, `<video>/<audio>/<iframe>` links preserved, inline SVG saved as `.svg` + `<text>` annotations, `colspan/rowspan` tables kept as HTML `<table>`, MHTML `Content-ID`/`Content-Location` resource rewriting |
| **Notebooks & Email** | `.ipynb`, `.eml`, `.msg` | `.ipynb`: code/markdown/raw cells, tags, attachments, stream/HTML/Markdown/LaTeX/JSON/image outputs & tracebacks. `.eml`: RFC 2047 headers, HTML/plain body, CID images & attachments. `.msg`: commercial-safe 2-tier (native `olefile` BSD-2-Clause OLE2 parser with attachments → `markitdown` MIT fallback) |
| **Mind Maps** | `.xmind` | Native JSON & legacy XML parser: sheets, `attached`/`detached`/`callout`/`summary` topics, multiline & `realHTML` notes, labels, markers, links, relationships & `resources/*` image extraction |
| **Databases** | `.db`, `.sqlite`, `.sqlite3` | Read-only SQLite dump: schema DDL (tables, views, indexes), row counts & rows as GFM tables (capped by `--max-rows`; skip with `--skip-db`) |
| **Calendar / Contacts / Feeds / Subtitles** | `.ics`, `.vcf`, `.opml`, `.rss`, `.atom`, `.srt`, `.vtt`, `.ass`, `.ssa`, `.lrc` | Native RFC 5545 / vCard (with Quoted-Printable decoding) / XML / timestamped subtitle parsers |
| **Archives** | `.zip`, `.tar`, `.tar.gz`, `.tgz`, `.tar.bz2`, `.tbz2`, `.tar.xz`, `.txz`, `.gz`, `.bz2`, `.xz`, optional `.7z`/`.rar` | Safe recursive unpacking (depth ≤ 2, 200 MB cap, zip-slip/tar-slip guard, GBK ZIP filename decoding, junk filtering), inner files routed through the full v3 pipeline |
| **Code, Config & Text** | `.py`, `.js`, `.ts`, `.go`, `.rs`, `.sql`, `.json`, `.yaml`, `.tex`, `.csv`, `.tsv`, `.md`, etc. | Dynamic fence blocks (`pick_fence`) or direct UTF-8 copy (`utf-8`/`utf-8-sig`/`gb18030`/`big5`/`cp1252` fallback) |
| **Images & Audio** | `.png`, `.jpg`, `.jpeg`, `.webp`, `.bmp`, `.tiff`, `.gif`, `.svg`, `.ico`, `.heic`, `.avif`, optional `.mp3`/`.wav`/`.m4a`/`.flac`/`.ogg`/`.aac` | Images copied to `_assets/` + Pillow dimensions & EXIF + optional `--ocr` / VLM API transcription. Audio skipped by default; enable with `--transcribe` |

## Usage

Run commands using the bundled scripts inside this skill directory (`<SKILL_DIR>/scripts/`):

```powershell
# Convert an entire folder
python "<SKILL_DIR>/scripts/batch_to_md.py" "<SOURCE_DIR>" --out "<OUTPUT_DIR>"

# Convert a single file directly to a .md file
python "<SKILL_DIR>/scripts/batch_to_md.py" "<SOURCE_FILE>" --out "<TARGET.md>"
```

### Key Flags
- `--ext .pdf,.docx,.xlsx`: Only convert matching extensions (writes `_MANIFEST_filtered.md`).
- `--pdf-engine {auto,native,docling,mineru,markitdown}`: Choose PDF backend (default: `auto` → `native`).
- `--max-rows N`: Max rows per Excel/ODS sheet or SQLite table (`0` = unlimited, default: `5000`).
- `--ocr`: Run local OCR on images and low-text/scanned PDF pages (requires `rapidocr-onnxruntime` or `pytesseract`).
- `--vlm-api-url URL --vlm-model MODEL --vlm-api-key KEY`: Optional OpenAI-compatible Vision API transcription for images and scanned PDF pages (also reads `BATCH_MD_VLM_URL` / `BATCH_MD_VLM_MODEL` / `BATCH_MD_VLM_KEY`).
- `--workers N`: Parallel worker threads for non-COM files (default: `1`).
- `--skip-archives` (alias `--skip-zip`), `--skip-db`, `--strip-nav`, `--transcribe`.
- `--overwrite`, `--clean-stale`, `--no-frontmatter`, `--dry-run`, `--skip-dirs dir1,dir2`.

### Commercial-Safe Embedded Packages & One-Command Installer
`batch-markdown` v3 uses **strictly permissive licenses (MIT / BSD / Apache-2.0 / HPND / PSF-2.0)** with zero GPL/AGPL/LGPL dependencies (see `THIRD_PARTY_LICENSES.md`):
- **`pypdf` (BSD-3-Clause)** is vendored directly inside `scripts/vendor/` for zero-install lossless PDF embedded image & outline extraction (replacing AGPL `PyMuPDF`).
- Run the embedded installer to install all commercial-safe fidelity enhancements (including `rapidocr-onnxruntime` Apache-2.0 local OCR):
  ```powershell
  python "<SKILL_DIR>/scripts/install_deps.py"
  # Optional: include MIT-licensed IBM Docling for deep-learning PDF layout parsing
  python "<SKILL_DIR>/scripts/install_deps.py" --profile full
  ```

## Output Checklist
After running, read `<OUTPUT_DIR>/_MANIFEST.md` and report:
- Total files, source size, and counts (`converted` / `copied` / `existed` / `empty` / `skipped` / `failed` / `stale_removed`)
- Engine breakdown and fidelity/risk flags
- Clickable link to `_MANIFEST.md` (or the output `.md` file in single-file mode).
