"""Shared constants, dataclasses, rendering helpers, OCR/VLM hooks, and metadata utilities."""

from __future__ import annotations

import base64
from dataclasses import dataclass, field
from datetime import datetime
import hashlib
import html as html_mod
import json
import mimetypes
import os
from pathlib import Path, PurePosixPath
import re
import shutil
import subprocess
import urllib.parse
import xml.etree.ElementTree as ET
import zipfile

DEFAULT_SKIP_DIRS = {
    ".git",
    ".hg",
    ".svn",
    "node_modules",
    "__pycache__",
    ".venv",
    "venv",
    "dist",
    "build",
    ".idea",
    ".vscode",
    ".pytest_cache",
    ".mypy_cache",
}

MARKDOWN_EXTS = {".md", ".markdown", ".mdx"}

SPECIAL_FILENAMES = {
    "dockerfile": "dockerfile",
    "makefile": "makefile",
    "cmakelists.txt": "cmake",
    "justfile": "make",
    "procfile": "yaml",
    "jenkinsfile": "groovy",
    "vagrantfile": "ruby",
    ".gitignore": "gitignore",
    ".gitattributes": "gitattributes",
    ".editorconfig": "ini",
    ".env": "dotenv",
    "license": "text",
    "readme": "text",
    "changelog": "text",
}

CODE_LANG_MAP = {
    ".py": "python",
    ".pyw": "python",
    ".pyi": "python",
    ".js": "javascript",
    ".mjs": "javascript",
    ".cjs": "javascript",
    ".ts": "typescript",
    ".mts": "typescript",
    ".tsx": "tsx",
    ".jsx": "jsx",
    ".java": "java",
    ".kt": "kotlin",
    ".kts": "kotlin",
    ".scala": "scala",
    ".groovy": "groovy",
    ".gradle": "groovy",
    ".go": "go",
    ".rs": "rust",
    ".c": "c",
    ".h": "c",
    ".cpp": "cpp",
    ".hpp": "cpp",
    ".cc": "cpp",
    ".cxx": "cpp",
    ".cs": "csharp",
    ".fs": "fsharp",
    ".vb": "vbnet",
    ".rb": "ruby",
    ".php": "php",
    ".swift": "swift",
    ".m": "objectivec",
    ".mm": "objectivec",
    ".dart": "dart",
    ".r": "r",
    ".rmd": "markdown",
    ".qmd": "markdown",
    ".jl": "julia",
    ".lua": "lua",
    ".pl": "perl",
    ".pm": "perl",
    ".ex": "elixir",
    ".exs": "elixir",
    ".erl": "erlang",
    ".hs": "haskell",
    ".clj": "clojure",
    ".elm": "elm",
    ".zig": "zig",
    ".nim": "nim",
    ".nix": "nix",
    ".sol": "solidity",
    ".sv": "systemverilog",
    ".v": "verilog",
    ".vhd": "vhdl",
    ".vhdl": "vhdl",
    ".asm": "asm",
    ".cu": "cuda",
    ".glsl": "glsl",
    ".hlsl": "hlsl",
    ".wgsl": "wgsl",
    ".awk": "awk",
    ".sh": "bash",
    ".bash": "bash",
    ".zsh": "zsh",
    ".fish": "fish",
    ".ps1": "powershell",
    ".psm1": "powershell",
    ".psd1": "powershell",
    ".bat": "bat",
    ".cmd": "bat",
    ".sql": "sql",
    ".json": "json",
    ".jsonc": "jsonc",
    ".json5": "json5",
    ".jsonl": "json",
    ".yaml": "yaml",
    ".yml": "yaml",
    ".toml": "toml",
    ".ini": "ini",
    ".cfg": "ini",
    ".conf": "conf",
    ".properties": "properties",
    ".env": "dotenv",
    ".http": "http",
    ".diff": "diff",
    ".patch": "diff",
    ".xml": "xml",
    ".xsl": "xml",
    ".xslt": "xml",
    ".xsd": "xml",
    ".plist": "xml",
    ".csproj": "xml",
    ".vbproj": "xml",
    ".pom": "xml",
    ".css": "css",
    ".scss": "scss",
    ".sass": "sass",
    ".less": "less",
    ".vue": "vue",
    ".svelte": "svelte",
    ".astro": "astro",
    ".proto": "protobuf",
    ".graphql": "graphql",
    ".gql": "graphql",
    ".prisma": "prisma",
    ".tf": "hcl",
    ".tfvars": "hcl",
    ".hcl": "hcl",
    ".cmake": "cmake",
    ".dockerfile": "dockerfile",
    ".tex": "latex",
    ".latex": "latex",
    ".bib": "bibtex",
}

PLAIN_TEXT_EXTS = {
    ".txt",
    ".log",
    ".csv",
    ".tsv",
    ".rst",
    ".adoc",
    ".asciidoc",
    ".org",
    ".textile",
    ".nfo",
}

RICH_DOCX_EXTS = {".docx", ".docm", ".dotx", ".dotm"}
RICH_XLSX_EXTS = {".xlsx", ".xlsm", ".xltx", ".xltm"}
LEGACY_XLS_EXTS = {".xls"}
RICH_PPTX_EXTS = {".pptx", ".pptm", ".ppsx", ".potx"}
RICH_HTML_EXTS = {".html", ".htm", ".xhtml"}
MHTML_EXTS = {".mhtml", ".mht"}
PDF_EXTS = {".pdf"}
ODT_EXTS = {".odt"}
ODS_EXTS = {".ods"}
ODP_EXTS = {".odp"}
EPUB_EXTS = {".epub"}
RTF_EXTS = {".rtf"}
EML_EXTS = {".eml"}
MSG_EXTS = {".msg"}
IPYNB_EXTS = {".ipynb"}
XMIND_EXTS = {".xmind"}
SQLITE_EXTS = {".db", ".sqlite", ".sqlite3"}
ICS_EXTS = {".ics"}
VCF_EXTS = {".vcf"}
FEED_EXTS = {".opml", ".rss", ".atom"}
SUBTITLE_EXTS = {".srt", ".vtt", ".ass", ".ssa", ".lrc"}

LEGACY_WORD_EXTS = {".doc", ".wps", ".dot"}
LEGACY_PPT_EXTS = {".ppt", ".pps", ".dps"}
LEGACY_EXCEL_COM_EXTS = {".xlsb", ".et"}

ZIP_EXTS = {".zip"}
TAR_EXTS = {".tar", ".tgz", ".tbz2", ".txz"}
SINGLE_COMPRESSED_EXTS = {".gz", ".bz2", ".xz"}
SEVENZ_EXTS = {".7z"}
RAR_EXTS = {".rar"}
ARCHIVE_EXTS = ZIP_EXTS | TAR_EXTS | SINGLE_COMPRESSED_EXTS | SEVENZ_EXTS | RAR_EXTS

IMAGE_EXTS = {
    ".png",
    ".jpg",
    ".jpeg",
    ".webp",
    ".bmp",
    ".tiff",
    ".tif",
    ".gif",
    ".svg",
    ".ico",
    ".heic",
    ".avif",
}

AUDIO_EXTS = {".mp3", ".wav", ".m4a", ".flac", ".ogg", ".aac"}

OFFICE_WEB_EXTS = (
    RICH_DOCX_EXTS
    | RICH_XLSX_EXTS
    | LEGACY_XLS_EXTS
    | RICH_PPTX_EXTS
    | RICH_HTML_EXTS
    | MHTML_EXTS
    | PDF_EXTS
    | ODT_EXTS
    | ODS_EXTS
    | ODP_EXTS
    | EPUB_EXTS
    | RTF_EXTS
    | MSG_EXTS
)

BINARY_SKIP_EXTS = {
    ".exe",
    ".dll",
    ".so",
    ".dylib",
    ".bin",
    ".iso",
    ".mp4",
    ".avi",
    ".mov",
    ".mkv",
    ".webm",
    ".pyc",
    ".pyo",
    ".class",
    ".o",
    ".obj",
    ".lib",
    ".a",
    ".woff",
    ".woff2",
    ".ttf",
    ".otf",
    ".eot",
}

# XML Namespaces
W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
R_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
C_NS = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
V_NS = "{urn:schemas-microsoft-com:vml}"
MC_NS = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
WP_NS = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
WPS_NS = "{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}"
P_NS = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
DC_NS = "{http://purl.org/dc/elements/1.1/}"
DCTERMS_NS = "{http://purl.org/dc/terms/}"
CP_NS = "{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}"

# OpenDocument Namespaces
ODF_TEXT_NS = "{urn:oasis:names:tc:opendocument:xmlns:text:1.0}"
ODF_TABLE_NS = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
ODF_DRAW_NS = "{urn:oasis:names:tc:opendocument:xmlns:drawing:1.0}"
ODF_OFFICE_NS = "{urn:oasis:names:tc:opendocument:xmlns:office:1.0}"
ODF_XLINK_NS = "{http://www.w3.org/1999/xlink}"
ODF_PRES_NS = "{urn:oasis:names:tc:opendocument:xmlns:presentation:1.0}"
ODF_META_NS = "{urn:oasis:names:tc:opendocument:xmlns:meta:1.0}"

# Limits & Patterns
ARCHIVE_MAX_DEPTH = 2
ARCHIVE_MAX_UNPACKED_BYTES = 200 * 1024 * 1024  # 200 MB
ANSI_RE = re.compile(r"\x1b\[[0-9;]*[A-Za-z]")
DATA_URI_RE = re.compile(r"^data:([^;,]+)?(?:;base64)?,(.*)$", re.S | re.I)

_RAPID_OCR_INITIALIZED = False
_RAPID_OCR_INSTANCE: object | None = None
_RAPID_OCR_ERROR: str | None = None


@dataclass
class ConvertOptions:
    enable_ocr: bool = False
    pdf_engine: str = "auto"  # auto | native | docling | mineru | markitdown
    max_rows: int = 5000  # 0 = unlimited
    skip_archives: bool = False
    skip_db: bool = False
    strip_nav: bool = False
    transcribe: bool = False
    vlm_api_url: str = ""
    vlm_model: str = ""
    vlm_api_key: str = ""
    include_frontmatter: bool = True

    def effective_vlm(self) -> tuple[str, str, str]:
        url = self.vlm_api_url or os.environ.get("BATCH_MD_VLM_URL", "")
        model = self.vlm_model or os.environ.get("BATCH_MD_VLM_MODEL", "")
        key = self.vlm_api_key or os.environ.get("BATCH_MD_VLM_KEY", "")
        return url.strip(), model.strip(), key.strip()


@dataclass
class ManifestEntry:
    src_rel: str
    dst_rel: str
    ext: str
    status: str  # converted | copied | existed | empty | skipped | failed
    chars: int = 0
    source_bytes: int = 0
    elapsed_ms: float = 0.0
    converter: str = ""
    risk_flags: list[str] = field(default_factory=list)
    note: str = ""


@dataclass
class ConvertResult:
    status: str  # converted | copied | empty | skipped
    note: str = ""
    chars: int = 0
    source_bytes: int = 0
    converter: str = ""
    risk_flags: list[str] = field(default_factory=list)
    extra_meta: dict[str, object] = field(default_factory=dict)


def url_encode_rel(rel_posix: str) -> str:
    return urllib.parse.quote(rel_posix, safe="/")


def sanitize_filename(name: str, fallback: str = "asset") -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", name).strip().strip(".")
    return cleaned or fallback


def pick_fence(text: str, min_len: int = 3) -> str:
    runs = [len(m.group(0)) for m in re.finditer(r"`+", text)]
    length = max([min_len] + [r + 1 for r in runs])
    return "`" * length


def strip_ansi(text: str) -> str:
    return ANSI_RE.sub("", text)


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def read_text_with_fallback(path: Path) -> str:
    """Read text file trying common UTF/CJK encodings safely."""
    for enc in ("utf-8", "utf-8-sig", "gb18030", "big5", "cp1252"):
        try:
            return path.read_text(encoding=enc)
        except UnicodeDecodeError:
            continue
    return path.read_text(encoding="utf-8", errors="replace")


def is_likely_text_file(path: Path) -> bool:
    try:
        chunk = path.read_bytes()[:4096]
    except OSError:
        return False
    return b"\x00" not in chunk


def is_junk_name(name: str) -> bool:
    low = name.lower()
    return (
        name.startswith("~$")
        or (name.startswith("~WRL") and low.endswith(".tmp"))
        or low in {"thumbs.db", "desktop.ini", ".ds_store"}
    )


def save_asset(
    data: bytes,
    asset_subdir: Path,
    filename: str,
    dst: Path,
    dst_root: Path,
) -> str:
    """Save binary asset under dst_root/_assets/<asset_subdir>/ with byte-exact dedup."""
    safe_name = sanitize_filename(filename, "asset.bin")
    rel_asset = Path("_assets") / asset_subdir / safe_name
    asset_dst = dst_root / rel_asset
    asset_dst.parent.mkdir(parents=True, exist_ok=True)
    if asset_dst.exists():
        try:
            if asset_dst.read_bytes() != data:
                stem = asset_dst.stem
                suffix = asset_dst.suffix
                i = 2
                while True:
                    cand = asset_dst.parent / f"{stem}_{i}{suffix}"
                    if not cand.exists() or cand.read_bytes() == data:
                        asset_dst = cand
                        rel_asset = cand.relative_to(dst_root)
                        break
                    i += 1
        except OSError:
            pass
    if not asset_dst.exists():
        asset_dst.write_bytes(data)

    try:
        rel_from_dst = os.path.relpath(asset_dst, start=dst.parent)
    except ValueError:
        rel_from_dst = rel_asset.as_posix()
    return url_encode_rel(Path(rel_from_dst).as_posix())


def format_frontmatter(
    src_rel: str,
    fmt: str,
    converter: str,
    risk_flags: list[str],
    source_sha256: str = "",
    source_bytes: int | None = None,
    extra: dict[str, object] | None = None,
) -> str:
    def yaml_str(val: str) -> str:
        return json.dumps(val, ensure_ascii=False)

    lines = [
        "---",
        f"source: {yaml_str(src_rel)}",
    ]
    if source_sha256:
        lines.append(f"source_sha256: {yaml_str(source_sha256)}")
    if source_bytes is not None:
        lines.append(f"source_bytes: {source_bytes}")
    lines.extend([
        f"format: {yaml_str(fmt)}",
        f"converter: {yaml_str(converter)}",
        f"converted_at: {yaml_str(datetime.now().strftime('%Y-%m-%d %H:%M:%S'))}",
    ])
    if risk_flags:
        lines.append(f"risk_flags: [{', '.join(yaml_str(f) for f in risk_flags)}]")
    else:
        lines.append("risk_flags: []")
    if extra:
        for k, v in extra.items():
            if v is None or v == "":
                continue
            if isinstance(v, bool):
                lines.append(f"{k}: {str(v).lower()}")
            elif isinstance(v, (int, float)):
                lines.append(f"{k}: {v}")
            elif isinstance(v, list):
                lines.append(f"{k}: [{', '.join(yaml_str(str(x)) for x in v)}]")
            else:
                lines.append(f"{k}: {yaml_str(str(v))}")
    lines.append("---")
    return "\n".join(lines) + "\n\n"


def finalize_markdown(
    body: str,
    src_rel: str,
    fmt: str,
    converter: str,
    risk_flags: list[str],
    include_frontmatter: bool,
    source_sha256: str = "",
    source_bytes: int | None = None,
    extra: dict[str, object] | None = None,
) -> str:
    body_clean = body.rstrip() + "\n" if body.strip() else ""
    if include_frontmatter:
        return (
            format_frontmatter(
                src_rel=src_rel,
                fmt=fmt,
                converter=converter,
                risk_flags=risk_flags,
                source_sha256=source_sha256,
                source_bytes=source_bytes,
                extra=extra,
            )
            + body_clean
        )
    return body_clean


def dedup_flags(flags: list[str]) -> list[str]:
    return list(dict.fromkeys(flags))


def escape_gfm_cell(text: str) -> str:
    s = text.replace("\r\n", "\n").replace("\r", "\n").strip()
    return s.replace("|", "\\|").replace("\n", "<br>")


def render_gfm_table(rows: list[list[str]]) -> str:
    if not rows:
        return ""
    max_cols = max(len(r) for r in rows)
    if max_cols == 0:
        return ""
    padded = [r + [""] * (max_cols - len(r)) for r in rows]
    header = "| " + " | ".join(escape_gfm_cell(c) for c in padded[0]) + " |"
    sep = "| " + " | ".join("---" for _ in range(max_cols)) + " |"
    lines = [header, sep]
    for row in padded[1:]:
        lines.append("| " + " | ".join(escape_gfm_cell(c) for c in row) + " |")
    return "\n".join(lines)


def render_html_table(grid: list[list[dict]], first_row_header: bool = True) -> str:
    lines = ["<table>"]
    for r_idx, row in enumerate(grid):
        lines.append("  <tr>")
        tag = "th" if (first_row_header and r_idx == 0) else "td"
        for cell in row:
            attrs = []
            cs = int(cell.get("colspan", 1) or 1)
            rs = int(cell.get("rowspan", 1) or 1)
            if cs > 1:
                attrs.append(f'colspan="{cs}"')
            if rs > 1:
                attrs.append(f'rowspan="{rs}"')
            attr_str = (" " + " ".join(attrs)) if attrs else ""
            raw = str(cell.get("text", "")).strip()
            esc = html_mod.escape(raw).replace("\n", "<br>")
            lines.append(f"    <{tag}{attr_str}>{esc}</{tag}>")
        lines.append("  </tr>")
    lines.append("</table>")
    return "\n".join(lines)


def _ext_from_mime(mime: str | None) -> str:
    if not mime:
        return ".bin"
    low = mime.lower().split(";")[0].strip()
    mapping = {
        "image/png": ".png",
        "image/jpeg": ".jpg",
        "image/jpg": ".jpg",
        "image/gif": ".gif",
        "image/webp": ".webp",
        "image/bmp": ".bmp",
        "image/svg+xml": ".svg",
        "image/tiff": ".tiff",
        "image/heic": ".heic",
        "image/avif": ".avif",
    }
    if low in mapping:
        return mapping[low]
    return mimetypes.guess_extension(low) or ".bin"


def parse_ooxml_core_props(zf: zipfile.ZipFile) -> dict[str, object]:
    """Extract standard Dublin Core metadata from docProps/core.xml."""
    meta: dict[str, object] = {}
    if "docProps/core.xml" not in zf.namelist():
        return meta
    try:
        root = ET.fromstring(zf.read("docProps/core.xml"))
    except Exception:
        return meta
    field_map = {
        f"{DC_NS}title": "doc_title",
        f"{DC_NS}creator": "doc_author",
        f"{DC_NS}subject": "doc_subject",
        f"{DC_NS}description": "doc_description",
        f"{CP_NS}keywords": "doc_keywords",
        f"{CP_NS}lastModifiedBy": "doc_last_modified_by",
        f"{DCTERMS_NS}created": "doc_created",
        f"{DCTERMS_NS}modified": "doc_modified",
    }
    for tag, key in field_map.items():
        el = root.find(tag)
        if el is not None and (el.text or "").strip():
            meta[key] = el.text.strip()
    return meta


def parse_rels_xml(zf: zipfile.ZipFile, rels_path: str) -> dict[str, tuple[str, str]]:
    """Return {rId: (target, type_suffix)}."""
    out: dict[str, tuple[str, str]] = {}
    if rels_path not in zf.namelist():
        return out
    try:
        root = ET.fromstring(zf.read(rels_path))
    except Exception:
        return out
    for rel in root.findall(f"{REL_NS}Relationship"):
        rid = rel.attrib.get("Id", "")
        target = rel.attrib.get("Target", "")
        rtype = rel.attrib.get("Type", "")
        if rid:
            out[rid] = (target, rtype.rsplit("/", 1)[-1])
    return out


def resolve_zip_target(base_dir: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    norm = PurePosixPath(base_dir) / PurePosixPath(target)
    parts: list[str] = []
    for p in norm.parts:
        if p == "..":
            if parts:
                parts.pop()
        elif p != ".":
            parts.append(p)
    return "/".join(parts)


def parse_ooxml_chart_xml(xml_bytes: bytes) -> str:
    """Extract chart title, categories, series names & cached numeric values from a DrawingML chart XML."""
    try:
        root = ET.fromstring(xml_bytes)
    except Exception:
        return ""
    title_parts = [
        (t.text or "").strip()
        for t in root.findall(f".//{C_NS}title//{A_NS}t")
        if (t.text or "").strip()
    ]
    if not title_parts:
        title_parts = [
            (v.text or "").strip()
            for v in root.findall(f".//{C_NS}title//{C_NS}v")
            if (v.text or "").strip()
        ]
    title = " ".join(title_parts).strip()

    series_list: list[tuple[str, list[str], list[str]]] = []
    for s_idx, ser in enumerate(root.findall(f".//{C_NS}ser"), start=1):
        # Series name
        sname_el = ser.find(f"{C_NS}tx//{C_NS}v")
        sname = (sname_el.text or "").strip() if sname_el is not None else f"系列{s_idx}"
        # Categories
        cats: list[str] = []
        cat_cache = ser.find(f"{C_NS}cat//{C_NS}strCache")
        if cat_cache is None:
            cat_cache = ser.find(f"{C_NS}cat//{C_NS}numCache")
        if cat_cache is not None:
            for pt in cat_cache.findall(f"{C_NS}pt"):
                v = pt.find(f"{C_NS}v")
                cats.append((v.text or "").strip() if v is not None else "")
        # Values
        vals: list[str] = []
        val_cache = ser.find(f"{C_NS}val//{C_NS}numCache")
        if val_cache is not None:
            for pt in val_cache.findall(f"{C_NS}pt"):
                v = pt.find(f"{C_NS}v")
                vals.append((v.text or "").strip() if v is not None else "")
        if not vals:
            ref_el = ser.find(f"{C_NS}val//{C_NS}f")
            if ref_el is not None and (ref_el.text or "").strip():
                vals = [f"(ref: {ref_el.text.strip()})"]
        series_list.append((sname, cats, vals))

    header = f"### 图表：{title}" if title else "### 图表"
    if not series_list:
        return f"{header}\n\n_（无缓存数据系列）_"

    # Use first non-empty categories list
    cats_ref = next((c for _, c, _ in series_list if c), [])
    max_len = max([len(cats_ref)] + [len(v) for _, _, v in series_list])
    if max_len == 0:
        return f"{header}\n\n_（无缓存数值）_"
    rows = [["类别"] + [s[0] for s in series_list]]
    for i in range(max_len):
        cat_lbl = cats_ref[i] if i < len(cats_ref) else f"#{i + 1}"
        row = [cat_lbl] + [s[2][i] if i < len(s[2]) else "" for s in series_list]
        rows.append(row)
    return f"{header}\n\n{render_gfm_table(rows)}"


def try_ocr_image(path: Path) -> tuple[str | None, str]:
    """Extract text from an image using cached RapidOCR singleton or pytesseract (chi_sim+eng)."""
    global _RAPID_OCR_INITIALIZED, _RAPID_OCR_INSTANCE, _RAPID_OCR_ERROR
    if not _RAPID_OCR_INITIALIZED:
        _RAPID_OCR_INITIALIZED = True
        try:
            from rapidocr_onnxruntime import RapidOCR  # type: ignore

            _RAPID_OCR_INSTANCE = RapidOCR()
        except Exception as exc:
            _RAPID_OCR_ERROR = f"RapidOCR unavailable ({type(exc).__name__})"

    if _RAPID_OCR_INSTANCE is not None:
        try:
            result, _ = _RAPID_OCR_INSTANCE(str(path))  # type: ignore[misc]
            if result:
                text = "\n".join(line[1] for line in result if len(line) > 1).strip()
                if text:
                    return text, "rapidocr"
            return None, "rapidocr (empty text)"
        except Exception as exc:
            ocr_err = f"rapidocr failed ({type(exc).__name__})"
    else:
        ocr_err = _RAPID_OCR_ERROR or "rapidocr unavailable"

    try:
        import pytesseract  # type: ignore
        from PIL import Image  # type: ignore

        img = Image.open(path)
        try:
            text = pytesseract.image_to_string(img, lang="chi_sim+eng").strip()
            used = "tesseract (chi_sim+eng)"
        except Exception:
            text = pytesseract.image_to_string(img).strip()
            used = "tesseract (default)"
        if text:
            return text, used
        return None, f"{used} (empty text)"
    except Exception as exc:
        return None, f"{ocr_err}; tesseract unavailable ({type(exc).__name__})"


def try_vlm_describe(
    image_path: Path,
    options: ConvertOptions,
    prompt: str = (
        "请完整、准确地转录这张图片中的所有文字、表格（用 Markdown/HTML 表格）、"
        "公式（用 LaTeX）和关键图表数据，不要遗漏任何信息，不要添加多余解释。"
    ),
) -> tuple[str | None, str]:
    """Optional OpenAI-compatible Vision API transcription when configured via CLI/env."""
    url, model, key = options.effective_vlm()
    if not url or not model:
        return None, "vlm not configured"
    try:
        import requests  # type: ignore

        mime = mimetypes.guess_type(str(image_path))[0] or "image/png"
        b64 = base64.b64encode(image_path.read_bytes()).decode("ascii")
        endpoint = url.rstrip("/")
        if not endpoint.endswith("/chat/completions"):
            endpoint = f"{endpoint}/chat/completions"
        headers = {"Content-Type": "application/json"}
        if key:
            headers["Authorization"] = f"Bearer {key}"
        payload = {
            "model": model,
            "messages": [
                {
                    "role": "user",
                    "content": [
                        {"type": "text", "text": prompt},
                        {
                            "type": "image_url",
                            "image_url": {"url": f"data:{mime};base64,{b64}"},
                        },
                    ],
                }
            ],
            "temperature": 0,
        }
        resp = requests.post(endpoint, headers=headers, json=payload, timeout=120)
        resp.raise_for_status()
        data = resp.json()
        content = data["choices"][0]["message"]["content"]
        if isinstance(content, list):
            text = "\n".join(
                part.get("text", "") for part in content if isinstance(part, dict)
            ).strip()
        else:
            text = str(content).strip()
        return (text or None), f"vlm ({model})"
    except Exception as exc:
        return None, f"vlm failed ({type(exc).__name__}: {exc})"


def try_pandoc_convert(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
) -> tuple[str | None, str]:
    """Optional Pandoc conversion helper if pandoc is installed on PATH."""
    pandoc_bin = shutil.which("pandoc")
    if not pandoc_bin:
        return None, "pandoc not installed"
    media_dir = dst_root / "_assets" / asset_subdir
    try:
        media_dir.mkdir(parents=True, exist_ok=True)
        proc = subprocess.run(
            [
                pandoc_bin,
                str(src),
                "-t",
                "gfm",
                "--wrap=none",
                f"--extract-media={media_dir}",
            ],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=120,
            check=False,
        )
        if proc.returncode != 0:
            return None, f"pandoc rc={proc.returncode}"
        out = proc.stdout.strip()
        if not out:
            return None, "pandoc empty output"
        # Clean empty media dir if nothing extracted
        if media_dir.exists() and not any(media_dir.rglob("*")):
            try:
                shutil.rmtree(media_dir)
            except OSError:
                pass
        else:
            # Rewrite absolute media dir paths to relative URL-encoded links
            try:
                rel_media = os.path.relpath(media_dir, start=dst.parent)
                rel_posix = url_encode_rel(Path(rel_media).as_posix())
                out = out.replace(str(media_dir), rel_posix).replace(
                    media_dir.as_posix(), rel_posix
                )
            except ValueError:
                pass
        return out, "pandoc"
    except Exception as exc:
        return None, f"pandoc failed ({type(exc).__name__})"
