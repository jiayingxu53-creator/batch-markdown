#!/usr/bin/env python3
"""Batch-convert local files or folders to high-fidelity Markdown (.md) — v3 engine."""

from __future__ import annotations

import argparse
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
import os
from pathlib import Path
import sys
import tempfile
import time

# Ensure sibling `converters` package and embedded commercial-safe `vendor` dir are importable
_SCRIPT_DIR = Path(__file__).resolve().parent
_VENDOR_DIR = _SCRIPT_DIR / "vendor"
for _p in (str(_SCRIPT_DIR), str(_VENDOR_DIR)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

from converters.archives import convert_archive
from converters.common import (
    ARCHIVE_EXTS,
    AUDIO_EXTS,
    BINARY_SKIP_EXTS,
    CODE_LANG_MAP,
    ConvertOptions,
    ConvertResult,
    DEFAULT_SKIP_DIRS,
    EML_EXTS,
    EPUB_EXTS,
    FEED_EXTS,
    ICS_EXTS,
    IMAGE_EXTS,
    IPYNB_EXTS,
    LEGACY_EXCEL_COM_EXTS,
    LEGACY_PPT_EXTS,
    LEGACY_WORD_EXTS,
    LEGACY_XLS_EXTS,
    MARKDOWN_EXTS,
    MHTML_EXTS,
    MSG_EXTS,
    ManifestEntry,
    ODP_EXTS,
    ODS_EXTS,
    ODT_EXTS,
    OFFICE_WEB_EXTS,
    PDF_EXTS,
    PLAIN_TEXT_EXTS,
    RICH_DOCX_EXTS,
    RICH_HTML_EXTS,
    RICH_PPTX_EXTS,
    RICH_XLSX_EXTS,
    RTF_EXTS,
    SPECIAL_FILENAMES,
    SQLITE_EXTS,
    SUBTITLE_EXTS,
    VCF_EXTS,
    XMIND_EXTS,
    dedup_flags,
    finalize_markdown,
    is_junk_name,
    is_likely_text_file,
    pick_fence,
    read_text_with_fallback,
    sanitize_filename,
    sha256_file,
    url_encode_rel,
)
from converters.odf_epub_rtf import (
    convert_epub_rich,
    convert_odp_rich,
    convert_ods_rich,
    convert_odt_rich,
    convert_rtf_rich,
)
from converters.office_com import ComConverter
from converters.office_docx import convert_docx_rich
from converters.office_pptx import convert_pptx_rich
from converters.office_xlsx import convert_xls_rich, convert_xlsx_rich
from converters.pdf_engine import convert_pdf_rich
from converters.structured import (
    convert_audio,
    convert_feed_or_opml,
    convert_ics,
    convert_image,
    convert_ipynb,
    convert_sqlite_db,
    convert_subtitle,
    convert_vcf,
    convert_xmind,
)
from converters.web_mail import (
    convert_eml,
    convert_html_rich,
    convert_mhtml_rich,
    convert_msg_rich,
)

COM_EXTS = LEGACY_WORD_EXTS | LEGACY_PPT_EXTS | LEGACY_EXCEL_COM_EXTS


def _is_archive_path(src: Path) -> bool:
    low = src.name.lower()
    if low.endswith((".tar.gz", ".tar.bz2", ".tar.xz")):
        return True
    return src.suffix.lower() in ARCHIVE_EXTS


def convert_to_markdown_body(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
    md_engine: object | None,
    com_converter: ComConverter | None,
    options: ConvertOptions,
    archive_depth: int = 0,
) -> tuple[str | None, list[str], str, dict[str, object]]:
    """Return (markdown_body or None if skipped, risk_flags, note, extra_meta)."""
    ext = src.suffix.lower()
    name_lower = src.name.lower()

    if ext in BINARY_SKIP_EXTS:
        return None, [], "binary format", {}

    if _is_archive_path(src):
        if options.skip_archives:
            return None, [], "archive skipped (--skip-archives)", {}

        def _dispatch(
            inner_src: Path,
            dst: Path,
            dst_root: Path,
            asset_subdir: Path,
            archive_depth: int,
        ) -> tuple[str | None, list[str], str, dict[str, object]]:
            return convert_to_markdown_body(
                inner_src,
                dst=dst,
                dst_root=dst_root,
                asset_subdir=asset_subdir,
                md_engine=md_engine,
                com_converter=com_converter,
                options=options,
                archive_depth=archive_depth,
            )

        return convert_archive(src, dst, dst_root, asset_subdir, _dispatch, depth=archive_depth)

    if ext in MARKDOWN_EXTS:
        return read_text_with_fallback(src), [], "markdown", {}

    if ext in IPYNB_EXTS:
        return convert_ipynb(src, dst, dst_root, asset_subdir)

    if ext in EML_EXTS:
        return convert_eml(src, dst, dst_root, asset_subdir, options)

    if ext in MSG_EXTS:
        return convert_msg_rich(src, dst, dst_root, asset_subdir, md_engine, options)

    if ext in XMIND_EXTS:
        return convert_xmind(src, dst, dst_root, asset_subdir)

    if ext in SQLITE_EXTS:
        if options.skip_db:
            return None, [], "database skipped (--skip-db)", {}
        return convert_sqlite_db(src, options)

    if ext in ICS_EXTS:
        return convert_ics(src)

    if ext in VCF_EXTS:
        return convert_vcf(src)

    if ext in FEED_EXTS:
        return convert_feed_or_opml(src)

    if ext in SUBTITLE_EXTS:
        return convert_subtitle(src)

    if ext in CODE_LANG_MAP or name_lower in SPECIAL_FILENAMES:
        lang = CODE_LANG_MAP.get(ext) or SPECIAL_FILENAMES.get(name_lower, "")
        content = read_text_with_fallback(src)
        fence = pick_fence(content)
        return f"# {src.name}\n\n{fence}{lang}\n{content.rstrip()}\n{fence}", [], f"code ({lang or 'text'})", {}

    if ext in PLAIN_TEXT_EXTS:
        content = read_text_with_fallback(src)
        extra_meta: dict[str, object] = {}
        if ext in {".csv", ".tsv"}:
            lines_list = content.splitlines()
            delim = "\t" if ext == ".tsv" else ","
            extra_meta["row_count"] = len(lines_list)
            if lines_list:
                extra_meta["col_count"] = len(lines_list[0].split(delim))
            fence = pick_fence(content)
            return f"# {src.name}\n\n{fence}{ext.lstrip('.')}\n{content.rstrip()}\n{fence}", [], "plain text", extra_meta
        return f"# {src.name}\n\n{content.rstrip()}", [], "plain text", extra_meta

    if ext in RICH_DOCX_EXTS:
        try:
            return convert_docx_rich(src, dst, dst_root, asset_subdir)
        except Exception as exc:
            if md_engine is not None:
                res = md_engine.convert(str(src))  # type: ignore[attr-defined]
                txt = getattr(res, "text_content", None) or str(res)
                return txt, [f"docx_fallback({type(exc).__name__})"], f"markitdown fallback ({type(exc).__name__})", {}
            raise

    if ext in RICH_XLSX_EXTS:
        try:
            return convert_xlsx_rich(src, dst, dst_root, asset_subdir, options)
        except Exception as exc:
            if md_engine is not None:
                res = md_engine.convert(str(src))  # type: ignore[attr-defined]
                txt = getattr(res, "text_content", None) or str(res)
                return txt, [f"xlsx_fallback({type(exc).__name__})"], f"markitdown fallback ({type(exc).__name__})", {}
            raise

    if ext in LEGACY_XLS_EXTS:
        try:
            return convert_xls_rich(src, options)
        except Exception as exc:
            if md_engine is not None:
                res = md_engine.convert(str(src))  # type: ignore[attr-defined]
                txt = getattr(res, "text_content", None) or str(res)
                return txt, [f"xls_fallback({type(exc).__name__})"], f"markitdown fallback ({type(exc).__name__})", {}
            raise

    if ext in RICH_PPTX_EXTS:
        try:
            return convert_pptx_rich(src, dst, dst_root, asset_subdir)
        except Exception as exc:
            if md_engine is not None:
                res = md_engine.convert(str(src))  # type: ignore[attr-defined]
                txt = getattr(res, "text_content", None) or str(res)
                return txt, [f"pptx_fallback({type(exc).__name__})"], f"markitdown fallback ({type(exc).__name__})", {}
            raise

    if ext in RICH_HTML_EXTS:
        try:
            return convert_html_rich(src, dst, dst_root, asset_subdir, options)
        except Exception as exc:
            if md_engine is not None:
                res = md_engine.convert(str(src))  # type: ignore[attr-defined]
                txt = getattr(res, "text_content", None) or str(res)
                return txt, [f"html_fallback({type(exc).__name__})"], f"markitdown fallback ({type(exc).__name__})", {}
            raise

    if ext in MHTML_EXTS:
        try:
            return convert_mhtml_rich(src, dst, dst_root, asset_subdir, options)
        except Exception as exc:
            if md_engine is not None:
                res = md_engine.convert(str(src))  # type: ignore[attr-defined]
                txt = getattr(res, "text_content", None) or str(res)
                return txt, [f"mhtml_fallback({type(exc).__name__})"], f"markitdown fallback ({type(exc).__name__})", {}
            raise

    if ext in ODT_EXTS:
        return convert_odt_rich(src, dst, dst_root, asset_subdir)

    if ext in ODS_EXTS:
        return convert_ods_rich(src, dst, dst_root, asset_subdir, options)

    if ext in ODP_EXTS:
        return convert_odp_rich(src, dst, dst_root, asset_subdir)

    if ext in EPUB_EXTS:
        return convert_epub_rich(src, dst, dst_root, asset_subdir, options)

    if ext in RTF_EXTS:
        return convert_rtf_rich(src, dst, dst_root, asset_subdir, com_converter=com_converter)

    if ext in PDF_EXTS:
        return convert_pdf_rich(src, dst, dst_root, asset_subdir, md_engine, options)

    if ext in COM_EXTS:
        if com_converter is None:
            raise RuntimeError(f"pywin32 COM converter is required for {ext} files")
        with tempfile.TemporaryDirectory() as tmpdir:
            modern_tmp = com_converter.to_modern_temp(src, Path(tmpdir))
            msuf = modern_tmp.suffix.lower()
            if msuf == ".docx":
                body_md, flags, note, extra = convert_docx_rich(modern_tmp, dst, dst_root, asset_subdir)
            elif msuf == ".pptx":
                body_md, flags, note, extra = convert_pptx_rich(modern_tmp, dst, dst_root, asset_subdir)
            elif msuf == ".xlsx":
                body_md, flags, note, extra = convert_xlsx_rich(modern_tmp, dst, dst_root, asset_subdir, options)
            else:
                raise RuntimeError(f"Unexpected COM output suffix: {msuf}")
            return body_md, flags, f"COM({ext}) + {note}", extra

    if ext in IMAGE_EXTS:
        return convert_image(src, dst, dst_root, asset_subdir, options)

    if ext in AUDIO_EXTS:
        return convert_audio(src, md_engine, options)

    if is_likely_text_file(src):
        content = read_text_with_fallback(src)
        fence = pick_fence(content)
        return f"# {src.name}\n\n{fence}text\n{content.rstrip()}\n{fence}", [], "text fallback", {}

    return None, [], f"unsupported binary ({ext or 'no ext'})", {}


def compute_output_paths(
    files: list[Path], src_root: Path, dst_root: Path
) -> dict[Path, Path]:
    """Map each source file to a Windows-safe, case-insensitive collision-free .md output path."""
    dir_stem_counts: dict[tuple[Path, str], int] = Counter()
    for f in files:
        rel_parent = f.relative_to(src_root).parent
        dir_stem_counts[(rel_parent, f.stem.lower())] += 1

    used_keys: set[tuple[Path, str]] = set()
    mapping: dict[Path, Path] = {}
    for f in files:
        rel = f.relative_to(src_root)
        if dir_stem_counts[(rel.parent, f.stem.lower())] > 1 and f.suffix:
            ext_tag = f.suffix.lstrip(".").lower()
            candidate_stem = f"{f.stem}_{ext_tag}"
        else:
            candidate_stem = f.stem

        final_stem = candidate_stem
        counter = 2
        while (rel.parent, final_stem.lower()) in used_keys:
            final_stem = f"{candidate_stem}_{counter}"
            counter += 1
        used_keys.add((rel.parent, final_stem.lower()))
        mapping[f] = dst_root / rel.parent / f"{final_stem}.md"
    return mapping


def collect_files(
    src_root: Path,
    dst_root: Path,
    skip_dirs: set[str],
    ext_filter: set[str] | None,
) -> list[Path]:
    collected: list[Path] = []
    dst_resolved = dst_root.resolve()
    src_resolved = src_root.resolve()

    for dirpath, dirnames, filenames in os.walk(src_resolved):
        cur = Path(dirpath)
        kept_dirs: list[str] = []
        for d in sorted(dirnames):
            if d in skip_dirs:
                continue
            cand = (cur / d).resolve()
            if cand == dst_resolved:
                continue
            kept_dirs.append(d)
        dirnames[:] = kept_dirs

        for fn in sorted(filenames):
            if is_junk_name(fn):
                continue
            p = cur / fn
            if ext_filter:
                low = p.name.lower()
                matched = p.suffix.lower() in ext_filter or any(low.endswith(e) for e in ext_filter)
                if not matched:
                    continue
            collected.append(p)
    return sorted(collected)


def convert_file(
    src: Path,
    dst: Path,
    dst_root: Path,
    src_root: Path,
    md_engine: object | None,
    com_converter: ComConverter | None,
    options: ConvertOptions,
) -> ConvertResult:
    src_rel = src.relative_to(src_root).as_posix()
    ext = src.suffix.lower() or "(none)"
    rel_parent = src.relative_to(src_root).parent
    asset_subdir = rel_parent / sanitize_filename(src.stem)
    source_bytes = src.stat().st_size

    body_md, flags, note, extra_meta = convert_to_markdown_body(
        src=src,
        dst=dst,
        dst_root=dst_root,
        asset_subdir=asset_subdir,
        md_engine=md_engine,
        com_converter=com_converter,
        options=options,
    )
    converter_name = note.split(";", 1)[0].split(" (", 1)[0].strip()
    if body_md is None:
        return ConvertResult(
            status="skipped",
            note=note,
            source_bytes=source_bytes,
            converter=converter_name,
        )

    flags = dedup_flags(flags)
    dst.parent.mkdir(parents=True, exist_ok=True)
    if ext in MARKDOWN_EXTS:
        dst.write_text(body_md, encoding="utf-8")
        return ConvertResult(
            status="copied",
            note=note,
            chars=len(body_md),
            source_bytes=source_bytes,
            converter=converter_name,
            risk_flags=flags,
            extra_meta=extra_meta,
        )

    src_sha = sha256_file(src) if options.include_frontmatter else ""
    final_md = finalize_markdown(
        body_md,
        src_rel=src_rel,
        fmt=ext,
        converter=converter_name,
        risk_flags=flags,
        include_frontmatter=options.include_frontmatter,
        source_sha256=src_sha,
        source_bytes=source_bytes,
        extra=extra_meta,
    )
    dst.write_text(final_md, encoding="utf-8")
    status = "empty" if not body_md.strip() else "converted"
    return ConvertResult(
        status=status,
        note=note,
        chars=len(body_md.strip()),
        source_bytes=source_bytes,
        converter=converter_name,
        risk_flags=flags,
        extra_meta=extra_meta,
    )


def clean_stale_outputs(dst_root: Path, valid_dsts: set[Path]) -> int:
    if not dst_root.exists():
        return 0
    valid_resolved = {p.resolve() for p in valid_dsts}
    assets_root = (dst_root / "_assets").resolve()
    removed = 0
    for p in list(dst_root.rglob("*.md")):
        pr = p.resolve()
        if pr.parent == dst_root.resolve() and p.name.startswith("_MANIFEST"):
            continue
        if assets_root in pr.parents:
            continue
        if pr not in valid_resolved:
            try:
                p.unlink()
                removed += 1
            except OSError:
                pass
    return removed


def _human_bytes(n: int) -> str:
    val = float(n)
    for unit in ("B", "KB", "MB", "GB"):
        if val < 1024.0 or unit == "GB":
            return f"{val:.1f} {unit}" if unit != "B" else f"{int(val)} B"
        val /= 1024.0
    return f"{n} B"


def write_manifest(
    entries: list[ManifestEntry],
    src_root: Path,
    dst_root: Path,
    is_filtered: bool,
    stale_removed: int,
) -> Path:
    dst_root.mkdir(parents=True, exist_ok=True)
    manifest_name = "_MANIFEST_filtered.md" if is_filtered else "_MANIFEST.md"
    manifest_path = dst_root / manifest_name
    status_counts = Counter(e.status for e in entries)
    ext_counts = Counter(e.ext for e in entries)
    conv_counts = Counter(e.converter for e in entries if e.converter and e.status in {"converted", "copied", "empty"})
    total_src_bytes = sum(e.source_bytes for e in entries)

    risk_buckets: Counter[str] = Counter()
    for e in entries:
        for fl in e.risk_flags:
            bucket = fl.split("(", 1)[0]
            risk_buckets[bucket] += 1

    title_suffix = "（按扩展名筛选）" if is_filtered else ""
    lines = [
        f"# 批量 Markdown 转换清单 v3{title_suffix}",
        "",
        f"- **生成时间**: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"- **源路径**: `{src_root}`",
        f"- **输出目录**: `{dst_root}`",
        f"- **扫描文件总数**: {len(entries)}（总大小 `{_human_bytes(total_src_bytes)}`）",
        (
            f"- **处理统计**: "
            f"新转换 `{status_counts['converted']}` | "
            f"已复制 `{status_counts['copied']}` | "
            f"已存在(复用) `{status_counts['existed']}` | "
            f"空输出警告 `{status_counts['empty']}` | "
            f"格式跳过 `{status_counts['skipped']}` | "
            f"失败 `{status_counts['failed']}`"
        ),
    ]
    if stale_removed:
        lines.append(f"- **已清理残留文件**: `{stale_removed}`")

    if risk_buckets:
        lines.extend([
            "",
            "## 保真度与风险标记汇总",
            "",
            "| 风险/增强标记 | 命中文件数 |",
            "| :--- | ---: |",
        ])
        for b, cnt in risk_buckets.most_common():
            lines.append(f"| `{b}` | {cnt} |")

    if conv_counts:
        lines.extend([
            "",
            "## 按解析引擎统计",
            "",
            "| 引擎 | 文件数 |",
            "| :--- | ---: |",
        ])
        for cname, cnt in conv_counts.most_common():
            lines.append(f"| `{cname}` | {cnt} |")

    lines.extend([
        "",
        "## 按扩展名统计",
        "",
        "| 扩展名 | 数量 |",
        "| :--- | ---: |",
    ])
    for ext, cnt in sorted(ext_counts.items(), key=lambda x: (-x[1], x[0])):
        lines.append(f"| `{ext}` | {cnt} |")

    lines.extend([
        "",
        "## 已处理文件明细",
        "",
        "| # | 源文件 | 输出 Markdown | 格式 | 状态 | 源文件大小 | 正文字符数 | 耗时 (ms) | 风险/增强标记 | 备注 |",
        "| ---: | :--- | :--- | :--- | :--- | ---: | ---: | ---: | :--- | :--- |",
    ])
    for idx, entry in enumerate(entries, start=1):
        if entry.status in {"converted", "copied", "existed", "empty"} and entry.dst_rel:
            encoded = url_encode_rel(entry.dst_rel)
            dst_cell = f"[{entry.dst_rel}]({encoded})"
        else:
            dst_cell = "-"
        flags_cell = ", ".join(f"`{f}`" for f in entry.risk_flags) if entry.risk_flags else "-"
        note_safe = entry.note.replace("|", "\\|").replace("\n", " ")
        lines.append(
            f"| {idx} | `{entry.src_rel}` | {dst_cell} | `{entry.ext}` | {entry.status} | "
            f"{_human_bytes(entry.source_bytes)} | {entry.chars:,} | {entry.elapsed_ms:.1f} | {flags_cell} | {note_safe} |"
        )

    manifest_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return manifest_path


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Convert local file or folder files to high-fidelity Markdown (.md) — v3 engine."
    )
    parser.add_argument("src", type=Path, help="Source file or folder path")
    parser.add_argument(
        "-o",
        "--out",
        type=Path,
        default=None,
        help="Output folder path (or target .md file when src is a single file)",
    )
    parser.add_argument("--ext", type=str, default=None, help="Comma-separated extensions to include")
    parser.add_argument("--skip-dirs", type=str, default="", help="Comma-separated extra directory names to skip")
    parser.add_argument("--overwrite", action="store_true", help="Overwrite existing .md files")
    parser.add_argument("--ocr", action="store_true", help="Run local OCR on images and scanned PDF pages")
    parser.add_argument(
        "--pdf-engine",
        choices=["auto", "native", "docling", "mineru", "markitdown"],
        default="auto",
        help="PDF conversion backend (default: auto -> native pdfplumber+pypdfium2+optional PyMuPDF)",
    )
    parser.add_argument(
        "--max-rows",
        type=int,
        default=5000,
        help="Max rows per spreadsheet sheet or SQLite table (0 = unlimited, default: 5000)",
    )
    parser.add_argument(
        "--skip-zip",
        "--skip-archives",
        dest="skip_archives",
        action="store_true",
        help="Skip archive files (.zip/.tar*/.gz/.bz2/.xz/.7z/.rar) instead of unpacking",
    )
    parser.add_argument("--skip-db", action="store_true", help="Skip SQLite database files")
    parser.add_argument("--strip-nav", action="store_true", help="Strip HTML <nav> elements")
    parser.add_argument("--transcribe", action="store_true", help="Transcribe audio files via markitdown if available")
    parser.add_argument("--vlm-api-url", type=str, default="", help="OpenAI-compatible Vision API base URL")
    parser.add_argument("--vlm-model", type=str, default="", help="Vision model name for --vlm-api-url")
    parser.add_argument("--vlm-api-key", type=str, default="", help="API key for --vlm-api-url")
    parser.add_argument("--workers", type=int, default=1, help="Parallel worker threads for non-COM files (default: 1)")
    parser.add_argument("--clean-stale", action="store_true", help="Remove orphaned .md files in output folder")
    parser.add_argument("--no-frontmatter", action="store_true", help="Omit YAML frontmatter metadata block")
    parser.add_argument("--dry-run", action="store_true", help="Print planned conversions without writing files")
    return parser.parse_args(argv)


def _should_reuse_existing(src: Path, dst: Path, overwrite: bool, options: ConvertOptions) -> bool:
    if not dst.exists() or overwrite:
        return False
    if dst.stat().st_mtime < src.stat().st_mtime:
        return False
    if options.enable_ocr and src.suffix.lower() in (IMAGE_EXTS | PDF_EXTS):
        try:
            head = dst.read_text(encoding="utf-8", errors="ignore")
            if "Extracted Text (OCR)" not in head and "OCR 识别" not in head:
                return False
        except OSError:
            return False
    return True


def main(argv: list[str] | None = None) -> int:
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[attr-defined]
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[attr-defined]
    except Exception:
        pass

    args = parse_args(argv)
    src_path = args.src.resolve()
    if not src_path.exists():
        print(f"Error: source path not found: {src_path}", file=sys.stderr)
        return 1

    options = ConvertOptions(
        enable_ocr=args.ocr,
        pdf_engine=args.pdf_engine,
        max_rows=args.max_rows,
        skip_archives=args.skip_archives,
        skip_db=args.skip_db,
        strip_nav=args.strip_nav,
        transcribe=args.transcribe,
        vlm_api_url=args.vlm_api_url,
        vlm_model=args.vlm_model,
        vlm_api_key=args.vlm_api_key,
        include_frontmatter=not args.no_frontmatter,
    )

    is_single_file = src_path.is_file()
    single_md_target: Path | None = None
    if is_single_file:
        src_root = src_path.parent
        files = [src_path]
        if args.out and args.out.suffix.lower() == ".md":
            single_md_target = args.out.resolve()
            dst_root = single_md_target.parent
            out_map = {src_path: single_md_target}
        else:
            dst_root = args.out.resolve() if args.out else src_root / f"{src_path.stem}_md"
            out_map = compute_output_paths(files, src_root, dst_root)
        ext_filter = None
    else:
        src_root = src_path
        dst_root = args.out.resolve() if args.out else src_root.parent / f"{src_root.name}_md"
        ext_filter = (
            {
                e.strip().lower() if e.strip().startswith(".") else f".{e.strip().lower()}"
                for e in args.ext.split(",")
                if e.strip()
            }
            if args.ext
            else None
        )
        skip_dirs = set(DEFAULT_SKIP_DIRS) | {d.strip() for d in args.skip_dirs.split(",") if d.strip()}
        files = collect_files(src_root, dst_root, skip_dirs, ext_filter)
        if not files:
            print("No matching files found.")
            return 0
        out_map = compute_output_paths(files, src_root, dst_root)

    needs_markitdown = any(
        f.suffix.lower() in OFFICE_WEB_EXTS
        or _is_archive_path(f)
        or (options.transcribe and f.suffix.lower() in AUDIO_EXTS)
        for f in files
    )
    md_engine = None
    if needs_markitdown and not args.dry_run:
        try:
            from markitdown import MarkItDown  # type: ignore

            md_engine = MarkItDown(enable_plugins=False)
        except ImportError:
            print(
                'Warning: "markitdown" is not installed; fallback coverage may be limited. '
                'Install with: pip install "markitdown[all]"',
                file=sys.stderr,
            )

    if args.dry_run:
        for src in files:
            print(f"[DRY-RUN] {src.relative_to(src_root).as_posix()} -> {out_map[src].relative_to(dst_root).as_posix()}")
        return 0

    def process_one(src: Path, com_conv: ComConverter | None) -> ManifestEntry:
        dst = out_map[src]
        src_rel = src.relative_to(src_root).as_posix()
        dst_rel = dst.relative_to(dst_root).as_posix()
        ext_label = src.suffix.lower() or "(none)"
        src_size = src.stat().st_size

        if _should_reuse_existing(src, dst, args.overwrite, options):
            try:
                existing_chars = len(dst.read_text(encoding="utf-8", errors="ignore").strip())
            except OSError:
                existing_chars = 0
            return ManifestEntry(
                src_rel=src_rel,
                dst_rel=dst_rel,
                ext=ext_label,
                status="existed",
                chars=existing_chars,
                source_bytes=src_size,
                note="up-to-date",
            )

        t0 = time.perf_counter()
        try:
            res = convert_file(
                src=src,
                dst=dst,
                dst_root=dst_root,
                src_root=src_root,
                md_engine=md_engine,
                com_converter=com_conv,
                options=options,
            )
            elapsed_ms = (time.perf_counter() - t0) * 1000.0
            print(f"[{res.status.upper()}] {src_rel} -> {dst_rel} ({res.note})")
            return ManifestEntry(
                src_rel=src_rel,
                dst_rel=dst_rel if res.status in {"converted", "copied", "empty"} else "",
                ext=ext_label,
                status=res.status,
                chars=res.chars,
                source_bytes=res.source_bytes,
                elapsed_ms=elapsed_ms,
                converter=res.converter,
                risk_flags=res.risk_flags,
                note=res.note,
            )
        except Exception as exc:
            elapsed_ms = (time.perf_counter() - t0) * 1000.0
            print(f"[FAIL] {src_rel}: {exc}", file=sys.stderr)
            return ManifestEntry(
                src_rel=src_rel,
                dst_rel="",
                ext=ext_label,
                status="failed",
                source_bytes=src_size,
                elapsed_ms=elapsed_ms,
                note=f"{type(exc).__name__}: {exc}",
            )

    entries_by_src: dict[Path, ManifestEntry] = {}
    # Route legacy Office COM files, RTF, and archives (which may contain inner .doc/.ppt/.et/.rtf)
    # onto the main thread with an active ComConverter so COM passthrough works reliably.
    com_files = [
        f for f in files
        if f.suffix.lower() in COM_EXTS or f.suffix.lower() in RTF_EXTS or _is_archive_path(f)
    ]
    non_com_files = [f for f in files if f not in set(com_files)]

    with ComConverter() as com_converter:
        # Run COM/RTF files safely on the main thread
        for src in com_files:
            entries_by_src[src] = process_one(src, com_converter)

        # Run non-COM files sequentially or in parallel worker pool
        workers = max(1, int(args.workers or 1))
        if workers > 1 and len(non_com_files) > 1:
            with ThreadPoolExecutor(max_workers=workers) as pool:
                fut_map = {pool.submit(process_one, src, None): src for src in non_com_files}
                for fut in as_completed(fut_map):
                    entries_by_src[fut_map[fut]] = fut.result()
        else:
            for src in non_com_files:
                entries_by_src[src] = process_one(src, None)

    entries = [entries_by_src[f] for f in files]
    counts = Counter(e.status for e in entries)

    if single_md_target is not None:
        print(
            f"\nDone. Output file: {single_md_target}\n"
            f"Converted: {counts['converted']}, Copied: {counts['copied']}, "
            f"Existed: {counts['existed']}, Empty: {counts['empty']}, "
            f"Skipped: {counts['skipped']}, Failed: {counts['failed']}"
        )
        return 0 if counts["failed"] == 0 else 2

    stale_removed = 0
    if args.clean_stale and not ext_filter and not is_single_file:
        stale_removed = clean_stale_outputs(dst_root, set(out_map.values()))
    manifest_path = write_manifest(
        entries,
        src_root,
        dst_root,
        is_filtered=bool(ext_filter),
        stale_removed=stale_removed,
    )
    print(
        f"\nDone. Output: {dst_root}\n"
        f"Converted: {counts['converted']}, Copied: {counts['copied']}, "
        f"Existed: {counts['existed']}, Empty: {counts['empty']}, "
        f"Skipped: {counts['skipped']}, Failed: {counts['failed']}, "
        f"StaleRemoved: {stale_removed}\n"
        f"Manifest: {manifest_path}"
    )
    return 0 if counts["failed"] == 0 else 2


if __name__ == "__main__":
    raise SystemExit(main())
