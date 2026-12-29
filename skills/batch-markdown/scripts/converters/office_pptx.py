"""High-fidelity native PowerPoint converter (.pptx/.pptm/.ppsx/.potx).

Preserves:
- Hidden slide tags, grouped shapes, speaker notes
- Run-level formatting (bold/italic) & hyperlinks
- Merged tables (HTML <table>) & native chart data tables
- SmartArt diagram text (ppt/diagrams/data*.xml)
- Slide comments (ppt/comments/comment*.xml + commentAuthors.xml)
- Pictures + unreferenced ppt/media/* & ppt/embeddings/* OLE assets
- Document core metadata (docProps/core.xml)
"""

from __future__ import annotations

from pathlib import Path
import re
import xml.etree.ElementTree as ET
import zipfile

from .common import (
    A_NS,
    P_NS,
    parse_ooxml_core_props,
    parse_rels_xml,
    render_gfm_table,
    render_html_table,
    resolve_zip_target,
    save_asset,
)


def _load_ppt_comments(zf: zipfile.ZipFile) -> dict[int, list[str]]:
    """Map slide_idx (1-based) -> formatted comment lines."""
    names = set(zf.namelist())
    authors: dict[str, str] = {}
    if "ppt/commentAuthors.xml" in names:
        try:
            aroot = ET.fromstring(zf.read("ppt/commentAuthors.xml"))
            for a_el in aroot.findall(f".//{P_NS}cmAuthor"):
                aid = a_el.attrib.get("id", "")
                name = a_el.attrib.get("name", "")
                if aid and name:
                    authors[aid] = name
        except Exception:
            pass

    slide_comments: dict[int, list[str]] = {}
    for nm in sorted(names):
        m = re.match(r"^ppt/slides/_rels/(slide(\d+)\.xml)\.rels$", nm)
        if not m:
            continue
        slide_num = int(m.group(2))
        rels = parse_rels_xml(zf, nm)
        for target, rtype in rels.values():
            if "comment" not in rtype.lower():
                continue
            zpath = resolve_zip_target("ppt/slides", target)
            if zpath not in names:
                continue
            try:
                croot = ET.fromstring(zf.read(zpath))
                for cm in croot.findall(f".//{P_NS}cm"):
                    aid = cm.attrib.get("authorId", "")
                    author = authors.get(aid, "")
                    dt = cm.attrib.get("dt", "")[:10]
                    txt_el = cm.find(f"{P_NS}text")
                    txt = (txt_el.text or "").strip() if txt_el is not None else ""
                    if txt:
                        meta = " · ".join(p for p in (author, dt) if p)
                        prefix = f"（{meta}）" if meta else ""
                        slide_comments.setdefault(slide_num, []).append(f"- {prefix}{txt}")
            except Exception:
                pass
    return slide_comments


def _load_ppt_smartart(zf: zipfile.ZipFile) -> dict[int, list[str]]:
    """Map slide_idx (1-based) -> SmartArt diagram text items."""
    names = set(zf.namelist())
    slide_smartart: dict[int, list[str]] = {}
    for nm in sorted(names):
        m = re.match(r"^ppt/slides/_rels/(slide(\d+)\.xml)\.rels$", nm)
        if not m:
            continue
        slide_num = int(m.group(2))
        rels = parse_rels_xml(zf, nm)
        for target, rtype in rels.values():
            if "diagramdata" not in rtype.lower():
                continue
            zpath = resolve_zip_target("ppt/slides", target)
            if zpath not in names:
                continue
            try:
                droot = ET.fromstring(zf.read(zpath))
                texts = [
                    (t.text or "").strip()
                    for t in droot.findall(f".//{A_NS}t")
                    if (t.text or "").strip()
                ]
                if texts:
                    slide_smartart.setdefault(slide_num, []).append(" → ".join(texts))
            except Exception:
                pass
    return slide_smartart


def _format_ppt_paragraph(p: object) -> str:
    parts: list[str] = []
    runs = getattr(p, "runs", None) or []
    if not runs:
        return (getattr(p, "text", "") or "").strip()
    for r in runs:
        txt = getattr(r, "text", "") or ""
        if not txt:
            continue
        hl = None
        try:
            hl = r.hyperlink.address
        except Exception:
            hl = None
        font = getattr(r, "font", None)
        is_bold = bool(getattr(font, "bold", False)) if font else False
        is_italic = bool(getattr(font, "italic", False)) if font else False
        if txt.strip():
            lead = txt[: len(txt) - len(txt.lstrip())]
            trail = txt[len(txt.rstrip()) :]
            core = txt.strip()
            if hl:
                core = f"[{core}]({hl})"
            elif is_bold and is_italic:
                core = f"***{core}***"
            elif is_bold:
                core = f"**{core}**"
            elif is_italic:
                core = f"*{core}*"
            parts.append(f"{lead}{core}{trail}")
        else:
            parts.append(txt)
    return "".join(parts).strip()


def convert_pptx_rich(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
) -> tuple[str, list[str], str, dict[str, object]]:
    """Native python-pptx parser with v3 lossless upgrades."""
    from pptx import Presentation  # type: ignore
    from pptx.enum.shapes import MSO_SHAPE_TYPE  # type: ignore

    extra_meta: dict[str, object] = {}
    slide_comments: dict[int, list[str]] = {}
    slide_smartart: dict[int, list[str]] = {}
    all_media_blobs: dict[str, bytes] = {}
    all_embeddings: dict[str, bytes] = {}
    emitted_media_blobs: set[bytes] = set()

    with zipfile.ZipFile(src, "r") as zf:
        extra_meta = parse_ooxml_core_props(zf)
        slide_comments = _load_ppt_comments(zf)
        slide_smartart = _load_ppt_smartart(zf)
        for nm in sorted(zf.namelist()):
            if nm.startswith("ppt/media/") and not nm.endswith("/"):
                all_media_blobs[nm] = zf.read(nm)
            elif nm.startswith("ppt/embeddings/") and not nm.endswith("/"):
                all_embeddings[nm] = zf.read(nm)

    prs = Presentation(str(src))
    extra_meta["slide_count"] = len(prs.slides)
    flags: list[str] = []
    hidden_slides = 0
    total_images = 0
    total_charts = 0
    total_notes = 0
    total_comments = 0
    total_smartart = 0
    total_ole = 0
    merged_tables = 0

    sections: list[str] = [f"# {src.stem}"]

    def process_shape(shape: object, slide_idx: int, blocks: list[str]) -> None:
        nonlocal total_images, total_charts, merged_tables
        stype = getattr(shape, "shape_type", None)

        if stype == MSO_SHAPE_TYPE.GROUP or hasattr(shape, "shapes"):
            sub_blocks: list[str] = []
            for sub in getattr(shape, "shapes", []):
                process_shape(sub, slide_idx, sub_blocks)
            if sub_blocks:
                blocks.append("\n\n".join(sub_blocks))
            return

        if getattr(shape, "has_table", False):
            tbl = shape.table  # type: ignore[attr-defined]
            has_merge = False
            grid: list[list[dict]] = []
            for r_idx in range(len(tbl.rows)):
                row_cells: list[dict] = []
                for c_idx in range(len(tbl.columns)):
                    cell = tbl.cell(r_idx, c_idx)
                    if getattr(cell, "is_spanned", False):
                        has_merge = True
                        continue
                    rs = int(getattr(cell, "span_height", 1) or 1)
                    cs = int(getattr(cell, "span_width", 1) or 1)
                    if rs > 1 or cs > 1:
                        has_merge = True
                    row_cells.append({
                        "text": (cell.text or "").strip(),
                        "rowspan": rs,
                        "colspan": cs,
                    })
                grid.append(row_cells)
            if has_merge:
                merged_tables += 1
                blocks.append(render_html_table(grid, first_row_header=True))
            else:
                blocks.append(render_gfm_table([[c["text"] for c in row] for row in grid]))
            return

        if getattr(shape, "has_chart", False):
            total_charts += 1
            chart = shape.chart  # type: ignore[attr-defined]
            ctitle = ""
            try:
                if chart.has_title:
                    ctitle = chart.chart_title.text_frame.text.strip()
            except Exception:
                pass
            header = f"### 图表：{ctitle}" if ctitle else "### 图表"
            try:
                cats = [str(c.label) for c in chart.plots[0].categories]
                rows = [["类别"] + [s.name or f"系列{i+1}" for i, s in enumerate(chart.series)]]
                for ci, cat in enumerate(cats):
                    r = [cat]
                    for s in chart.series:
                        vals = list(s.values)
                        r.append("" if ci >= len(vals) or vals[ci] is None else str(vals[ci]))
                    rows.append(r)
                blocks.append(f"{header}\n\n{render_gfm_table(rows)}")
            except Exception:
                blocks.append(f"{header}\n\n_（未能提取图表数值）_")
            return

        if stype == MSO_SHAPE_TYPE.PICTURE:
            try:
                img = shape.image  # type: ignore[attr-defined]
                ext = (img.ext or "png").lower()
                blob = img.blob
                emitted_media_blobs.add(blob)
                total_images += 1
                fname = f"slide{slide_idx}_img{total_images}.{ext}"
                link = save_asset(blob, asset_subdir, fname, dst, dst_root)
                blocks.append(f"![{fname}]({link})")
            except Exception:
                blocks.append("_（图片提取失败）_")
            return

        if getattr(shape, "has_text_frame", False):
            tf = shape.text_frame  # type: ignore[attr-defined]
            lines: list[str] = []
            for p in tf.paragraphs:
                pt = _format_ppt_paragraph(p)
                if not pt:
                    continue
                lvl = getattr(p, "level", 0) or 0
                if lvl > 0:
                    lines.append(f"{'  ' * (lvl - 1)}- {pt}")
                else:
                    lines.append(pt)
            if lines:
                blocks.append("\n".join(lines))

    for s_idx, slide in enumerate(prs.slides, start=1):
        is_hidden = slide._element.get("show") == "0"
        if is_hidden:
            hidden_slides += 1
            sections.append(f"## Slide {s_idx} [隐藏页]")
        else:
            sections.append(f"## Slide {s_idx}")

        slide_blocks: list[str] = []
        for shape in slide.shapes:
            process_shape(shape, s_idx, slide_blocks)
        sections.extend(slide_blocks)

        if s_idx in slide_smartart:
            sa_lines = ["### SmartArt 图示"]
            for sa in slide_smartart[s_idx]:
                total_smartart += 1
                sa_lines.append(f"- {sa}")
            sections.append("\n".join(sa_lines))

        if slide.has_notes_slide:
            try:
                note_txt = slide.notes_slide.notes_text_frame.text.strip()
                if note_txt:
                    total_notes += 1
                    sections.append(f"### 演讲者备注\n{note_txt}")
            except Exception:
                pass

        if s_idx in slide_comments:
            total_comments += len(slide_comments[s_idx])
            sections.append("### 幻灯片批注\n" + "\n".join(slide_comments[s_idx]))

    # Unreferenced media (e.g. background SVG, audio, video)
    orphan_media: list[str] = []
    for zpath, blob in all_media_blobs.items():
        if blob in emitted_media_blobs:
            continue
        fname = Path(zpath).name
        link = save_asset(blob, asset_subdir, fname, dst, dst_root)
        total_images += 1
        ext_low = Path(fname).suffix.lower()
        if ext_low in {".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp", ".svg"}:
            orphan_media.append(f"- ![{fname}]({link})")
        else:
            orphan_media.append(f"- [{fname}]({link}) ({len(blob):,} bytes)")
    if orphan_media:
        sections.append("## 其他内嵌媒体 (Media)\n" + "\n".join(orphan_media))

    if all_embeddings:
        ole_lines = ["## 内嵌对象/附件 (OLE Embeddings)"]
        for zpath, blob in all_embeddings.items():
            fname = Path(zpath).name
            link = save_asset(blob, asset_subdir, fname, dst, dst_root)
            total_ole += 1
            ole_lines.append(f"- [{fname}]({link}) ({len(blob):,} bytes)")
        sections.append("\n".join(ole_lines))

    if hidden_slides:
        flags.append(f"hidden_slides({hidden_slides})")
    if total_images:
        flags.append(f"embedded_media({total_images})")
    if total_charts:
        flags.append(f"charts({total_charts})")
    if total_smartart:
        flags.append(f"smartart({total_smartart})")
    if total_notes:
        flags.append(f"speaker_notes({total_notes})")
    if total_comments:
        flags.append(f"comments({total_comments})")
    if total_ole:
        flags.append(f"embedded_ole({total_ole})")
    if merged_tables:
        flags.append(f"merged_tables({merged_tables})")

    note = "pptx-native" + (f"; {', '.join(flags)}" if flags else "")
    return "\n\n".join(sections), flags, note, extra_meta
