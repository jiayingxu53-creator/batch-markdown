"""Zero-dependency native parsers for OpenDocument (.odt/.ods/.odp), EPUB (.epub), and RTF (.rtf)."""

from __future__ import annotations

from pathlib import Path, PurePosixPath
import re
import tempfile
import xml.etree.ElementTree as ET
import zipfile

from .common import (
    ConvertOptions,
    DC_NS,
    ODF_DRAW_NS,
    ODF_META_NS,
    ODF_OFFICE_NS,
    ODF_PRES_NS,
    ODF_TABLE_NS,
    ODF_TEXT_NS,
    ODF_XLINK_NS,
    _ext_from_mime,
    render_gfm_table,
    render_html_table,
    save_asset,
)


def _parse_odf_meta(zf: zipfile.ZipFile) -> dict[str, object]:
    meta: dict[str, object] = {}
    if "meta.xml" not in zf.namelist():
        return meta
    try:
        root = ET.fromstring(zf.read("meta.xml"))
    except Exception:
        return meta
    for tag, key in (
        (f".//{DC_NS}title", "doc_title"),
        (f".//{DC_NS}creator", "doc_author"),
        (f".//{DC_NS}subject", "doc_subject"),
        (f".//{DC_NS}description", "doc_description"),
        (f".//{ODF_META_NS}initial-creator", "doc_author"),
        (f".//{ODF_META_NS}creation-date", "doc_created"),
    ):
        el = root.find(tag)
        if el is not None and (el.text or "").strip() and key not in meta:
            meta[key] = el.text.strip()
    return meta


def _odf_extract_img(
    zf: zipfile.ZipFile,
    href: str,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
    emitted: set[str],
) -> str | None:
    clean = href.lstrip("./").lstrip("/")
    if clean in zf.namelist():
        emitted.add(clean)
        return save_asset(zf.read(clean), asset_subdir, Path(clean).name, dst, dst_root)
    return None


def _odf_inline_text(
    el: ET.Element,
    zf: zipfile.ZipFile,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
    emitted: set[str],
    notes: list[str],
    comments: list[str],
) -> str:
    parts: list[str] = []
    if el.text:
        parts.append(el.text)
    for ch in el:
        tag = ch.tag
        if tag == f"{ODF_TEXT_NS}s":
            cnt = int(ch.attrib.get(f"{ODF_TEXT_NS}c", "1") or "1")
            parts.append(" " * cnt)
        elif tag == f"{ODF_TEXT_NS}tab":
            parts.append("\t")
        elif tag == f"{ODF_TEXT_NS}line-break":
            parts.append("\n")
        elif tag == f"{ODF_TEXT_NS}a":
            href = ch.attrib.get(f"{ODF_XLINK_NS}href", "")
            inner = _odf_inline_text(ch, zf, dst, dst_root, asset_subdir, emitted, notes, comments)
            parts.append(f"[{inner}]({href})" if href and inner.strip() else inner)
        elif tag == f"{ODF_TEXT_NS}note":
            cite_el = ch.find(f"{ODF_TEXT_NS}note-citation")
            nid = (cite_el.text or str(len(notes) + 1)).strip() if cite_el is not None else str(len(notes) + 1)
            body_el = ch.find(f"{ODF_TEXT_NS}note-body")
            btxt = ""
            if body_el is not None:
                btxt = " ".join("".join(p.itertext()).strip() for p in body_el if "".join(p.itertext()).strip())
            if btxt:
                notes.append(f"- [^fn{nid}]: {btxt}")
                parts.append(f"[^fn{nid}]")
        elif tag == f"{ODF_OFFICE_NS}annotation":
            author_el = ch.find(f"{DC_NS}creator")
            author = (author_el.text or "").strip() if author_el is not None else ""
            ptxts = ["".join(p.itertext()).strip() for p in ch.findall(f"{ODF_TEXT_NS}p")]
            ctxt = " ".join(x for x in ptxts if x)
            if ctxt:
                cid = len(comments) + 1
                meta = f"（{author}）" if author else ""
                comments.append(f"- [^c{cid}]{meta}: {ctxt}")
                parts.append(f"[^c{cid}]")
        elif tag == f"{ODF_DRAW_NS}frame":
            for img_el in ch.findall(f".//{ODF_DRAW_NS}image"):
                href = img_el.attrib.get(f"{ODF_XLINK_NS}href", "")
                link = _odf_extract_img(zf, href, dst, dst_root, asset_subdir, emitted)
                if link:
                    parts.append(f"![{Path(href).name}]({link})")
            for tb in ch.findall(f".//{ODF_DRAW_NS}text-box"):
                tb_txt = " ".join("".join(p.itertext()).strip() for p in tb.findall(f".//{ODF_TEXT_NS}p"))
                if tb_txt.strip():
                    parts.append(f"\n> [文本框] {tb_txt.strip()}\n")
        else:
            parts.append(_odf_inline_text(ch, zf, dst, dst_root, asset_subdir, emitted, notes, comments))
        if ch.tail:
            parts.append(ch.tail)
    return "".join(parts)


def _odf_render_table(
    tbl_el: ET.Element,
    zf: zipfile.ZipFile,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
    emitted: set[str],
    notes: list[str],
    comments: list[str],
    max_rows: int = 0,
) -> tuple[str, bool, bool, int]:
    """Return (markdown_table, has_merge, truncated, formula_count)."""
    has_merge = False
    truncated = False
    formula_count = 0
    raw_rows = tbl_el.findall(f".//{ODF_TABLE_NS}table-row")
    grid: list[list[dict]] = []
    # Only direct child rows + table-header-rows
    direct_rows: list[ET.Element] = []
    for ch in tbl_el:
        if ch.tag == f"{ODF_TABLE_NS}table-row":
            direct_rows.append(ch)
        elif ch.tag == f"{ODF_TABLE_NS}table-header-rows":
            direct_rows.extend(ch.findall(f"{ODF_TABLE_NS}table-row"))
    if not direct_rows:
        direct_rows = raw_rows

    for row_el in direct_rows:
        row_rep = int(row_el.attrib.get(f"{ODF_TABLE_NS}number-rows-repeated", "1") or "1")
        row_cells: list[dict] = []
        row_has_content = False
        for cell in row_el:
            if cell.tag == f"{ODF_TABLE_NS}covered-table-cell":
                has_merge = True
                continue
            if cell.tag != f"{ODF_TABLE_NS}table-cell":
                continue
            col_rep = int(cell.attrib.get(f"{ODF_TABLE_NS}number-columns-repeated", "1") or "1")
            cs = int(cell.attrib.get(f"{ODF_TABLE_NS}number-columns-spanned", "1") or "1")
            rs = int(cell.attrib.get(f"{ODF_TABLE_NS}number-rows-spanned", "1") or "1")
            if cs > 1 or rs > 1:
                has_merge = True
            formula = cell.attrib.get(f"{ODF_TABLE_NS}formula", "")
            ptxts = [
                _odf_inline_text(p, zf, dst, dst_root, asset_subdir, emitted, notes, comments).strip()
                for p in cell.findall(f"{ODF_TEXT_NS}p")
            ]
            txt = "\n".join(x for x in ptxts if x).strip()
            if formula:
                formula_count += 1
                if not txt:
                    txt = formula
            if txt:
                row_has_content = True
            # Avoid exploding trailing empty columns (ODS routinely has 1024 repeated empty cells)
            if not txt and col_rep > 20:
                continue
            actual_rep = min(col_rep, 200)
            for _ in range(actual_rep):
                row_cells.append({"text": txt, "colspan": cs, "rowspan": rs})
        if not row_has_content and row_rep > 10:
            continue
        # Trim trailing empty cells
        while row_cells and not row_cells[-1]["text"] and row_cells[-1]["colspan"] == 1:
            row_cells.pop()
        if not row_cells:
            continue
        for _ in range(min(row_rep, 50)):
            if max_rows > 0 and len(grid) >= max_rows:
                truncated = True
                break
            grid.append(row_cells)
        if truncated:
            break

    if not grid:
        return "", has_merge, truncated, formula_count
    if has_merge:
        return render_html_table(grid, first_row_header=True), has_merge, truncated, formula_count
    return render_gfm_table([[c["text"] for c in r] for r in grid]), has_merge, truncated, formula_count


def convert_odt_rich(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
) -> tuple[str, list[str], str, dict[str, object]]:
    flags: list[str] = []
    notes: list[str] = []
    comments: list[str] = []
    emitted: set[str] = set()
    merged_tables = 0
    tracked_count = 0

    with zipfile.ZipFile(src, "r") as zf:
        extra_meta = _parse_odf_meta(zf)
        root = ET.fromstring(zf.read("content.xml"))
        body_el = root.find(f".//{ODF_OFFICE_NS}text")
        if body_el is None:
            raise ValueError("Missing office:text in ODT content.xml")

        sections: list[str] = []

        def walk(container: ET.Element, list_depth: int = 0) -> None:
            nonlocal merged_tables, tracked_count
            for ch in container:
                tag = ch.tag
                if tag == f"{ODF_TEXT_NS}h":
                    lvl = max(1, min(6, int(ch.attrib.get(f"{ODF_TEXT_NS}outline-level", "1") or "1")))
                    txt = _odf_inline_text(ch, zf, dst, dst_root, asset_subdir, emitted, notes, comments).strip()
                    if txt:
                        sections.append(f"{'#' * lvl} {txt}")
                elif tag == f"{ODF_TEXT_NS}p":
                    txt = _odf_inline_text(ch, zf, dst, dst_root, asset_subdir, emitted, notes, comments).strip()
                    if txt:
                        if list_depth > 0:
                            sections.append(f"{'  ' * (list_depth - 1)}- {txt}")
                        else:
                            sections.append(txt)
                elif tag == f"{ODF_TEXT_NS}list":
                    for item in ch.findall(f"{ODF_TEXT_NS}list-item"):
                        walk(item, list_depth + 1)
                elif tag == f"{ODF_TABLE_NS}table":
                    tmd, has_m, _, _ = _odf_render_table(ch, zf, dst, dst_root, asset_subdir, emitted, notes, comments)
                    if tmd:
                        if has_m:
                            merged_tables += 1
                        sections.append(tmd)
                elif tag == f"{ODF_TEXT_NS}tracked-changes":
                    for cr in ch.findall(f"{ODF_TEXT_NS}changed-region"):
                        tracked_count += 1
                elif tag == f"{ODF_TEXT_NS}section":
                    walk(ch, list_depth)

        walk(body_el)

        # Orphan pictures
        for nm in sorted(zf.namelist()):
            if nm.startswith("Pictures/") and not nm.endswith("/") and nm not in emitted:
                link = _odf_extract_img(zf, nm, dst, dst_root, asset_subdir, emitted)
                if link:
                    sections.append(f"![{Path(nm).name}]({link})")

    if comments:
        sections.append("## 批注 (Comments)\n" + "\n".join(comments))
        flags.append(f"comments({len(comments)})")
    if notes:
        sections.append("## 脚注与尾注 (Notes)\n" + "\n".join(notes))
        flags.append(f"footnotes({len(notes)})")
    if emitted:
        flags.append(f"embedded_media({len(emitted)})")
    if merged_tables:
        flags.append(f"merged_tables({merged_tables})")
    if tracked_count:
        flags.append(f"track_changes({tracked_count})")

    md_text = "\n\n".join(sections).strip()
    note = "odt-native" + (f"; {', '.join(flags)}" if flags else "")
    return md_text, flags, note, extra_meta


def convert_ods_rich(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
    options: ConvertOptions,
) -> tuple[str, list[str], str, dict[str, object]]:
    flags: list[str] = []
    comments: list[str] = []
    notes: list[str] = []
    emitted: set[str] = set()
    merged_sheets = 0
    total_formulas = 0
    sections: list[str] = [f"# {src.stem}"]

    with zipfile.ZipFile(src, "r") as zf:
        extra_meta = _parse_odf_meta(zf)
        root = ET.fromstring(zf.read("content.xml"))
        tables = root.findall(f".//{ODF_OFFICE_NS}spreadsheet/{ODF_TABLE_NS}table")
        extra_meta["sheet_count"] = len(tables)
        for tbl in tables:
            sname = tbl.attrib.get(f"{ODF_TABLE_NS}name", "Sheet")
            sections.append(f"## {sname}")
            tmd, has_m, trunc, fcnt = _odf_render_table(
                tbl, zf, dst, dst_root, asset_subdir, emitted, notes, comments, max_rows=options.max_rows
            )
            total_formulas += fcnt
            if has_m:
                merged_sheets += 1
            if tmd:
                sections.append(tmd)
            else:
                sections.append("_（空工作表）_")
            if trunc:
                flags.append(f"truncated_rows({sname})")
                sections.append(f"> 警告：工作表已截断至前 {options.max_rows} 行。")

    if comments:
        sections.append("## 批注 (Comments)\n" + "\n".join(comments))
        flags.append(f"comments({len(comments)})")
    if total_formulas:
        flags.append(f"formulas({total_formulas})")
    if merged_sheets:
        flags.append(f"merged_tables({merged_sheets})")
    if emitted:
        flags.append(f"embedded_media({len(emitted)})")

    note = "ods-native" + (f"; {', '.join(flags)}" if flags else "")
    return "\n\n".join(sections).strip(), flags, note, extra_meta


def convert_odp_rich(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
) -> tuple[str, list[str], str, dict[str, object]]:
    flags: list[str] = []
    notes: list[str] = []
    comments: list[str] = []
    emitted: set[str] = set()
    speaker_notes = 0
    sections: list[str] = [f"# {src.stem}"]

    with zipfile.ZipFile(src, "r") as zf:
        extra_meta = _parse_odf_meta(zf)
        root = ET.fromstring(zf.read("content.xml"))
        pages = root.findall(f".//{ODF_OFFICE_NS}presentation/{ODF_DRAW_NS}page")
        extra_meta["slide_count"] = len(pages)
        for idx, page in enumerate(pages, start=1):
            pname = page.attrib.get(f"{ODF_DRAW_NS}name", f"Slide {idx}")
            sections.append(f"## {pname}")
            for frame in page.findall(f".//{ODF_DRAW_NS}frame"):
                # Skip frames inside presentation:notes (handled separately)
                for tb in frame.findall(f"{ODF_DRAW_NS}text-box"):
                    lines = [
                        _odf_inline_text(p, zf, dst, dst_root, asset_subdir, emitted, notes, comments).strip()
                        for p in tb.findall(f".//{ODF_TEXT_NS}p")
                    ]
                    lines = [ln for ln in lines if ln]
                    if lines:
                        sections.append("\n".join(lines))
                for img in frame.findall(f"{ODF_DRAW_NS}image"):
                    href = img.attrib.get(f"{ODF_XLINK_NS}href", "")
                    link = _odf_extract_img(zf, href, dst, dst_root, asset_subdir, emitted)
                    if link:
                        sections.append(f"![{Path(href).name}]({link})")
                for tbl in frame.findall(f"{ODF_TABLE_NS}table"):
                    tmd, _, _, _ = _odf_render_table(tbl, zf, dst, dst_root, asset_subdir, emitted, notes, comments)
                    if tmd:
                        sections.append(tmd)
            pres_note = page.find(f"{ODF_PRES_NS}notes")
            if pres_note is not None:
                ntxts = ["".join(p.itertext()).strip() for p in pres_note.findall(f".//{ODF_TEXT_NS}p")]
                ntxts = [t for t in ntxts if t]
                if ntxts:
                    speaker_notes += 1
                    sections.append("### 演讲者备注\n" + "\n".join(ntxts))

    if speaker_notes:
        flags.append(f"speaker_notes({speaker_notes})")
    if comments:
        sections.append("## 批注 (Comments)\n" + "\n".join(comments))
        flags.append(f"comments({len(comments)})")
    if emitted:
        flags.append(f"embedded_media({len(emitted)})")

    note = "odp-native" + (f"; {', '.join(flags)}" if flags else "")
    return "\n\n".join(sections).strip(), flags, note, extra_meta


# ---------------------------------------------------------------------------
# EPUB native parser
# ---------------------------------------------------------------------------

def convert_epub_rich(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
    options: ConvertOptions,
) -> tuple[str, list[str], str, dict[str, object]]:
    from .web_mail import convert_html_string

    flags: list[str] = []
    extra_meta: dict[str, object] = {}
    sections: list[str] = []

    with zipfile.ZipFile(src, "r") as zf:
        names = set(zf.namelist())
        if "META-INF/container.xml" not in names:
            raise ValueError("Missing META-INF/container.xml in EPUB")
        cont = ET.fromstring(zf.read("META-INF/container.xml"))
        rootfile = cont.find(".//{urn:oasis:names:tc:opendocument:xmlns:container}rootfile")
        if rootfile is None:
            raise ValueError("Missing rootfile in EPUB container.xml")
        opf_path = rootfile.attrib["full-path"]
        opf_dir = str(PurePosixPath(opf_path).parent)
        opf_dir = "" if opf_dir == "." else opf_dir
        opf_root = ET.fromstring(zf.read(opf_path))

        # Metadata
        for tag, key in (
            (f".//{DC_NS}title", "doc_title"),
            (f".//{DC_NS}creator", "doc_author"),
            (f".//{DC_NS}language", "doc_language"),
            (f".//{DC_NS}publisher", "doc_publisher"),
            (f".//{DC_NS}date", "doc_date"),
        ):
            el = opf_root.find(tag)
            if el is not None and (el.text or "").strip():
                extra_meta[key] = el.text.strip()

        title = str(extra_meta.get("doc_title") or src.stem)
        sections.append(f"# {title}")

        def resolve_opf_href(base_dir: str, href: str) -> str:
            clean = href.split("#", 1)[0]
            if not base_dir:
                parts = list(PurePosixPath(clean).parts)
            else:
                parts = list((PurePosixPath(base_dir) / PurePosixPath(clean)).parts)
            stack: list[str] = []
            for p in parts:
                if p == "..":
                    if stack:
                        stack.pop()
                elif p not in (".", ""):
                    stack.append(p)
            return "/".join(stack)

        # Manifest & spine
        manifest: dict[str, tuple[str, str]] = {}  # id -> (zip_path, media_type)
        opf_ns = opf_root.tag.split("}")[0] + "}" if opf_root.tag.startswith("{") else ""
        for item in opf_root.findall(f".//{opf_ns}manifest/{opf_ns}item"):
            iid = item.attrib.get("id", "")
            href = item.attrib.get("href", "")
            mtype = item.attrib.get("media-type", "")
            if iid and href:
                manifest[iid] = (resolve_opf_href(opf_dir, href), mtype)

        spine_ids = [
            ir.attrib.get("idref", "")
            for ir in opf_root.findall(f".//{opf_ns}spine/{opf_ns}itemref")
        ]

        # Extract all image assets in manifest
        img_link_map: dict[str, str] = {}
        for iid, (zpath, mtype) in manifest.items():
            if mtype.startswith("image/") and zpath in names:
                ext = _ext_from_mime(mtype)
                fname = Path(zpath).name or f"{iid}{ext}"
                img_link_map[zpath] = save_asset(zf.read(zpath), asset_subdir, fname, dst, dst_root)

        if img_link_map:
            flags.append(f"embedded_media({len(img_link_map)})")

        chapter_count = 0
        for idref in spine_ids:
            if idref not in manifest:
                continue
            zpath, mtype = manifest[idref]
            if zpath not in names or "html" not in mtype.lower():
                continue
            chapter_dir = str(PurePosixPath(zpath).parent)
            chapter_dir = "" if chapter_dir == "." else chapter_dir
            raw_html = zf.read(zpath).decode("utf-8", errors="replace")

            # Rewrite relative image src paths to extracted asset links
            def _rewrite_img(m: re.Match[str]) -> str:
                prefix, quote, orig_src = m.group(1), m.group(2), m.group(3)
                if orig_src.startswith(("http://", "https://", "data:")):
                    return m.group(0)
                resolved = resolve_opf_href(chapter_dir, orig_src)
                if resolved in img_link_map:
                    return f"{prefix}{quote}{img_link_map[resolved]}{quote}"
                return m.group(0)

            rewritten = re.sub(r'(<img\b[^>]*?\bsrc=)([\'"])([^\'"]+)\2', _rewrite_img, raw_html, flags=re.I)
            ch_md, ch_flags, _ = convert_html_string(
                rewritten,
                dst=dst,
                dst_root=dst_root,
                asset_subdir=asset_subdir,
                options=options,
                include_title=False,
            )
            if ch_md.strip():
                chapter_count += 1
                sections.append(ch_md.strip())
            flags.extend(ch_flags)

        extra_meta["chapter_count"] = chapter_count

    note = "epub-native" + (f"; chapters={chapter_count}" if chapter_count else "")
    return "\n\n".join(sections).strip(), flags, note, extra_meta


# ---------------------------------------------------------------------------
# Pure-Python RTF parser (with CJK codepage, Unicode \uN, tables & \pict images)
# ---------------------------------------------------------------------------

_RTF_SKIP_DESTINATIONS = {
    "fonttbl",
    "colortbl",
    "stylesheet",
    "info",
    "generator",
    "listtable",
    "listoverridetable",
    "revtbl",
    "rsidtbl",
    "xmlnstbl",
    "mmathPr",
    "themedata",
    "colorschememapping",
    "datastore",
    "latentstyles",
    "blipuid",
}


def convert_rtf_rich(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
    com_converter: object | None = None,
) -> tuple[str, list[str], str, dict[str, object]]:
    """Try optional Word/WPS COM -> docx_rich on Windows, otherwise pure-Python lossless RTF parser."""
    if com_converter is not None:
        from .office_docx import convert_docx_rich

        with tempfile.TemporaryDirectory() as td:
            modern = com_converter.try_rtf_to_docx(src, Path(td))  # type: ignore[attr-defined]
            if modern is not None and modern.exists():
                md, flags, note, extra = convert_docx_rich(modern, dst, dst_root, asset_subdir)
                return md, flags, f"COM(.rtf) + {note}", extra

    raw_bytes = src.read_bytes()
    text = raw_bytes.decode("latin-1")

    # Detect ANSI codepage (e.g. \ansicpg936 -> gb18030)
    cp_match = re.search(r"\\ansicpg(\d+)", text[:2048])
    cp_num = int(cp_match.group(1)) if cp_match else 1252
    if cp_num == 936:
        codepage = "gb18030"
    elif cp_num == 950:
        codepage = "big5"
    elif cp_num == 932:
        codepage = "cp932"
    elif cp_num == 949:
        codepage = "cp949"
    else:
        codepage = f"cp{cp_num}"

    out: list[str] = []
    byte_buf = bytearray()
    flags: list[str] = []
    img_count = 0

    def flush_bytes() -> None:
        if byte_buf:
            try:
                out.append(byte_buf.decode(codepage))
            except Exception:
                out.append(byte_buf.decode("utf-8", errors="replace"))
            byte_buf.clear()

    def extract_pict_group(pict_str: str) -> None:
        nonlocal img_count
        ext = None
        if "\\pngblip" in pict_str:
            ext = ".png"
        elif "\\jpegblip" in pict_str:
            ext = ".jpg"
        if not ext:
            return
        # Strip outer braces, then any nested {...} property groups and control words
        inner = pict_str[1:-1] if pict_str.startswith("{") and pict_str.endswith("}") else pict_str
        while True:
            nxt_inner = re.sub(r"\{[^{}]*\}", "", inner)
            if nxt_inner == inner:
                break
            inner = nxt_inner
        stripped = re.sub(r"\\[a-zA-Z]+-?\d*\s?", "", inner)
        hex_only = re.sub(r"[^0-9a-fA-F]", "", stripped)
        if len(hex_only) >= 16 and len(hex_only) % 2 == 0:
            try:
                blob = bytes.fromhex(hex_only)
                img_count += 1
                fname = f"rtf_img_{img_count}{ext}"
                link = save_asset(blob, asset_subdir, fname, dst, dst_root)
                out.append(f"\n\n![{fname}]({link})\n\n")
            except Exception:
                pass

    i = 0
    n = len(text)
    stack: list[tuple[bool, int]] = []  # (skip, uc_skip)
    skip = False
    uc_skip = 1
    skip_chars_remaining = 0

    while i < n:
        ch = text[i]
        if ch == "{":
            flush_bytes()
            # Peek destination
            j = i + 1
            while j < n and text[j] in " \r\n":
                j += 1
            if j < n and text[j] == "\\":
                if j + 1 < n and text[j + 1] == "*":
                    # Ignorable destination
                    stack.append((skip, uc_skip))
                    skip = True
                    i = j + 2
                    continue
                m = re.match(r"\\([a-zA-Z]+)", text[j:])
                if m:
                    word = m.group(1)
                    if word == "pict" and not skip:
                        # Capture balanced {...} for pict
                        depth = 1
                        k = i + 1
                        while k < n and depth > 0:
                            if text[k] == "{":
                                depth += 1
                            elif text[k] == "}":
                                depth -= 1
                            k += 1
                        extract_pict_group(text[i:k])
                        i = k
                        continue
                    if word in _RTF_SKIP_DESTINATIONS:
                        stack.append((skip, uc_skip))
                        skip = True
                        i = j + len(m.group(0))
                        continue
            stack.append((skip, uc_skip))
            i += 1
        elif ch == "}":
            flush_bytes()
            if stack:
                skip, uc_skip = stack.pop()
            i += 1
        elif ch == "\\":
            i += 1
            if i >= n:
                break
            nxt = text[i]
            if nxt in "\\{}":
                if not skip:
                    if skip_chars_remaining > 0:
                        skip_chars_remaining -= 1
                    else:
                        flush_bytes()
                        out.append(nxt)
                i += 1
            elif nxt == "'":
                if i + 2 < n:
                    hex_pair = text[i + 1 : i + 3]
                    i += 3
                    if not skip:
                        if skip_chars_remaining > 0:
                            skip_chars_remaining -= 1
                        else:
                            try:
                                byte_buf.append(int(hex_pair, 16))
                            except ValueError:
                                pass
                else:
                    i += 1
            elif nxt == "~":
                if not skip:
                    flush_bytes()
                    out.append(" ")
                i += 1
            elif nxt in "-_":
                if not skip and nxt == "_":
                    flush_bytes()
                    out.append("-")
                i += 1
            elif nxt in "\r\n":
                if not skip:
                    flush_bytes()
                    out.append("\n")
                i += 1
            else:
                m = re.match(r"([a-zA-Z]+)(-?\d+)? ?", text[i:])
                if m:
                    word = m.group(1)
                    param = m.group(2)
                    i += len(m.group(0))
                    if skip:
                        continue
                    if word == "uc" and param is not None:
                        uc_skip = max(0, int(param))
                    elif word == "u" and param is not None:
                        flush_bytes()
                        val = int(param)
                        if val < 0:
                            val += 65536
                        try:
                            out.append(chr(val))
                        except ValueError:
                            pass
                        skip_chars_remaining = uc_skip
                    elif word in {"par", "line"}:
                        flush_bytes()
                        out.append("\n")
                    elif word == "tab":
                        flush_bytes()
                        out.append("\t")
                    elif word == "cell":
                        flush_bytes()
                        out.append(" | ")
                    elif word == "row":
                        flush_bytes()
                        out.append("\n")
                    elif word == "emdash":
                        flush_bytes()
                        out.append("—")
                    elif word == "endash":
                        flush_bytes()
                        out.append("–")
                    elif word == "lquote":
                        flush_bytes()
                        out.append("‘")
                    elif word == "rquote":
                        flush_bytes()
                        out.append("’")
                    elif word == "ldblquote":
                        flush_bytes()
                        out.append("“")
                    elif word == "rdblquote":
                        flush_bytes()
                        out.append("”")
                else:
                    i += 1
        elif ch in "\r\n":
            i += 1
        else:
            if not skip:
                if skip_chars_remaining > 0:
                    skip_chars_remaining -= 1
                else:
                    flush_bytes()
                    out.append(ch)
            i += 1

    flush_bytes()
    body = "".join(out)
    body = re.sub(r"[ \t]+\n", "\n", body)
    body = re.sub(r"\n{3,}", "\n\n", body).strip()
    if img_count:
        flags.append(f"embedded_media({img_count})")
    note = f"rtf-native (cp={codepage})" + (f"; {', '.join(flags)}" if flags else "")
    return body, flags, note, {}
