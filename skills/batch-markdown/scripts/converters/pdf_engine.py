"""Tiered high-fidelity commercial-safe PDF converter.

Backends:
- native (default): pdfplumber (MIT) + pypdfium2 (Apache-2.0/BSD-3) + pypdf (BSD-3-Clause)
  * Zero AGPL/GPL dependencies (PyMuPDF/fitz is intentionally excluded).
  * Extracts bookmarks/TOC, per-page text & structured tables in reading order without duplication,
    exact embedded raster images via pypdf (with pypdfium2 crop fallback), annotations & links,
    document metadata, pypdfium2 page-count & scanned_pdf fallback, and optional OCR/VLM.
- docling (optional, MIT): IBM Docling deep-learning layout/table parser.
- mineru (optional, external CLI only): OpenDataLab MinerU if user installed externally.
- markitdown (MIT): lightweight text fallback.
"""

from __future__ import annotations

import io
from pathlib import Path
import re
import shutil
import subprocess
import tempfile

from .common import (
    ConvertOptions,
    render_gfm_table,
    save_asset,
    try_ocr_image,
    try_vlm_describe,
)


def _point_in_bbox(cx: float, cy: float, bbox: tuple[float, float, float, float], pad: float = 1.0) -> bool:
    x0, top, x1, bottom = bbox
    return (x0 - pad) <= cx <= (x1 + pad) and (top - pad) <= cy <= (bottom + pad)


def _extract_pdf_toc_pypdfium(pdfium_doc: object) -> list[tuple[int, str, int]]:
    """Return list of (level, title, page_1based) from PDF bookmarks via pypdfium2."""
    toc: list[tuple[int, str, int]] = []
    try:
        for item in pdfium_doc.get_toc():  # type: ignore[attr-defined]
            lvl = int(getattr(item, "level", 0) or 0) + 1
            title = (getattr(item, "title", "") or "").strip()
            pidx = getattr(item, "page_index", None)
            if title:
                pnum = (int(pidx) + 1) if pidx is not None and int(pidx) >= 0 else 0
                toc.append((lvl, title, pnum))
    except Exception:
        pass
    return toc


def _extract_pdf_toc_pypdf(pypdf_reader: object) -> list[tuple[int, str, int]]:
    """Fallback TOC extraction via pypdf (BSD-3-Clause)."""
    toc: list[tuple[int, str, int]] = []
    try:
        outline = getattr(pypdf_reader, "outline", None) or []

        def walk(items: list[object], lvl: int) -> None:
            for item in items:
                if isinstance(item, list):
                    walk(item, lvl + 1)
                else:
                    title = str(getattr(item, "title", "") or "").strip()
                    if title:
                        pnum = 0
                        try:
                            pnum = int(pypdf_reader.get_destination_page_number(item)) + 1  # type: ignore[attr-defined]
                        except Exception:
                            pnum = 0
                        toc.append((lvl, title, pnum))

        walk(outline, 1)
    except Exception:
        pass
    return toc


def _try_docling(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
) -> tuple[str, list[str], str, dict[str, object]] | None:
    try:
        from docling.document_converter import DocumentConverter  # type: ignore
    except ImportError:
        return None
    conv = DocumentConverter()
    res = conv.convert(str(src))
    doc = res.document
    md_text = doc.export_to_markdown()
    flags: list[str] = []
    extra: dict[str, object] = {}
    if hasattr(doc, "pages") and doc.pages:
        extra["page_count"] = len(doc.pages)
    img_count = 0
    for idx, pic in enumerate(getattr(doc, "pictures", []) or [], start=1):
        try:
            img_obj = pic.get_image(doc)
            if img_obj is not None:
                buf = io.BytesIO()
                img_obj.save(buf, format="PNG")
                link = save_asset(buf.getvalue(), asset_subdir, f"docling_fig_{idx}.png", dst, dst_root)
                img_count += 1
                md_text += f"\n\n![docling_fig_{idx}.png]({link})"
        except Exception:
            pass
    if img_count:
        flags.append(f"embedded_media({img_count})")
    return md_text.strip(), flags, "docling", extra


def _try_mineru(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
) -> tuple[str, list[str], str, dict[str, object]] | None:
    mineru_bin = shutil.which("mineru") or shutil.which("magic-pdf")
    if not mineru_bin:
        return None
    with tempfile.TemporaryDirectory() as td:
        out_dir = Path(td)
        cmd = [mineru_bin, "-p", str(src), "-o", str(out_dir)]
        proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=600)
        if proc.returncode != 0:
            raise RuntimeError(f"MinerU exited with {proc.returncode}: {proc.stderr[:300]}")
        md_files = list(out_dir.rglob("*.md"))
        if not md_files:
            raise RuntimeError("MinerU produced no .md output")
        md_file = md_files[0]
        md_text = md_file.read_text(encoding="utf-8", errors="replace")
        img_count = 0
        for img_path in list(md_file.parent.rglob("*")):
            if img_path.is_file() and img_path.suffix.lower() in {".png", ".jpg", ".jpeg", ".webp", ".svg"}:
                link = save_asset(img_path.read_bytes(), asset_subdir, img_path.name, dst, dst_root)
                rel_old = img_path.relative_to(md_file.parent).as_posix()
                md_text = md_text.replace(rel_old, link)
                img_count += 1
        flags = [f"embedded_media({img_count})"] if img_count else []
        return md_text.strip(), flags, "mineru", {}


def _extract_page_images_pypdf(
    pypdf_reader: object,
    page_idx_0: int,
    p_idx: int,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
) -> list[str]:
    """Losslessly extract embedded raster images from a PDF page via pypdf (BSD-3-Clause)."""
    links: list[str] = []
    try:
        pages = getattr(pypdf_reader, "pages", None)
        if not pages or page_idx_0 >= len(pages):
            return links
        page = pages[page_idx_0]
        for im_idx, img_file in enumerate(getattr(page, "images", []) or [], start=1):
            data = getattr(img_file, "data", None)
            if not data or len(data) < 64:
                continue
            # Filter tiny 1px spacer/mask images when Pillow can inspect dimensions
            try:
                from PIL import Image  # type: ignore

                with Image.open(io.BytesIO(data)) as pil_im:
                    if pil_im.width < 24 or pil_im.height < 24:
                        continue
            except Exception:
                pass
            raw_name = getattr(img_file, "name", "") or f"page{p_idx}_img{im_idx}.png"
            ext = Path(raw_name).suffix.lower() or ".png"
            fname = f"page{p_idx}_img{im_idx}{ext}"
            link = save_asset(data, asset_subdir, fname, dst, dst_root)
            links.append(f"![{fname}]({link})")
    except Exception:
        pass
    return links


def _render_ocr_vlm_for_page(
    pdfium_doc: object,
    p_idx: int,
    options: ConvertOptions,
    use_vlm: bool,
) -> list[str]:
    out_blocks: list[str] = []
    try:
        pil_img = pdfium_doc[p_idx - 1].render(scale=2.0).to_pil()  # type: ignore[index]
        with tempfile.TemporaryDirectory() as td:
            img_path = Path(td) / f"page_{p_idx}.png"
            pil_img.save(img_path)
            if use_vlm:
                vlm_txt, vlm_diag = try_vlm_describe(img_path, options)
                if vlm_txt:
                    out_blocks.append(f"### Page {p_idx} (VLM 转录)\n\n{vlm_txt}")
                else:
                    out_blocks.append(f"> VLM 未提取文本 ({vlm_diag})")
            if options.enable_ocr:
                ocr_txt, ocr_diag = try_ocr_image(img_path)
                if ocr_txt:
                    out_blocks.append(f"### Page {p_idx} (OCR 识别)\n\n{ocr_txt}")
                elif not use_vlm:
                    out_blocks.append(f"> OCR 未提取文本 ({ocr_diag})")
    except Exception as exc:
        out_blocks.append(f"> 渲染识别失败 ({type(exc).__name__})")
    return out_blocks


def _extract_native_pdf(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
    md_engine: object | None,
    options: ConvertOptions,
) -> tuple[str, list[str], str, dict[str, object]]:
    flags: list[str] = []
    extra_meta: dict[str, object] = {}
    low_text_pages: list[int] = []
    table_count = 0
    image_count = 0
    annot_count = 0
    link_count = 0
    pypdf_reader = None
    pdfium_doc = None

    # Commercial-safe pypdf (BSD-3-Clause) for exact lossless embedded image extraction & TOC fallback
    try:
        from pypdf import PdfReader  # type: ignore

        pypdf_reader = PdfReader(str(src))
    except Exception:
        pypdf_reader = None

    # pypdfium2 (Apache-2.0/BSD-3-Clause) for page count fallback, TOC, image crop & OCR rendering
    try:
        import pypdfium2 as pdfium  # type: ignore

        pdfium_doc = pdfium.PdfDocument(str(src))
    except Exception:
        pdfium_doc = None

    sections: list[str] = [f"# {src.stem}"]

    # TOC / Bookmarks
    toc: list[tuple[int, str, int]] = []
    if pdfium_doc is not None:
        toc = _extract_pdf_toc_pypdfium(pdfium_doc)
    if not toc and pypdf_reader is not None:
        toc = _extract_pdf_toc_pypdf(pypdf_reader)

    if toc:
        toc_lines = ["## 文档目录 (TOC)"]
        for lvl, title, pnum in toc:
            indent = "  " * max(0, lvl - 1)
            page_tag = f" (p.{pnum})" if pnum > 0 else ""
            toc_lines.append(f"{indent}- {title}{page_tag}")
        sections.append("\n".join(toc_lines))
        extra_meta["has_toc"] = True

    total_pages = 0
    pdfplumber_pages = 0
    all_plain_text_len = 0
    pdfplumber_failed = False
    vlm_url, vlm_model, _ = options.effective_vlm()
    use_vlm = bool(vlm_url and vlm_model)

    try:
        try:
            import pdfplumber  # type: ignore

            with pdfplumber.open(str(src)) as pdf:
                total_pages = len(pdf.pages)
                pdfplumber_pages = total_pages
                if total_pages > 0:
                    extra_meta["page_count"] = total_pages
                meta = pdf.metadata or {}
                for pdf_key, meta_key in (
                    ("Title", "doc_title"),
                    ("Author", "doc_author"),
                    ("Subject", "doc_subject"),
                    ("Creator", "doc_creator"),
                    ("Producer", "doc_producer"),
                ):
                    val = meta.get(pdf_key)
                    if val and str(val).strip():
                        extra_meta[meta_key] = str(val).strip()

                for p_idx, page in enumerate(pdf.pages, start=1):
                    page_blocks: list[tuple[float, str]] = []
                    page_raw_text = (page.extract_text() or "").strip()
                    all_plain_text_len += len(re.sub(r"\s+", "", page_raw_text))
                    is_low_text = len(re.sub(r"\s+", "", page_raw_text)) < 20
                    if is_low_text:
                        low_text_pages.append(p_idx)

                    # 1. Detect tables
                    table_bboxes: list[tuple[float, float, float, float]] = []
                    try:
                        tables = page.find_tables()
                    except Exception:
                        tables = []
                    for tbl in tables:
                        try:
                            rows = tbl.extract() or []
                            cleaned_rows = [
                                ["" if c is None else str(c).strip() for c in r]
                                for r in rows
                                if any(c is not None and str(c).strip() for c in r)
                            ]
                            if len(cleaned_rows) < 2 and (not cleaned_rows or len(cleaned_rows[0]) < 2):
                                continue
                            table_bboxes.append(tbl.bbox)
                            table_count += 1
                            page_blocks.append((tbl.bbox[1], render_gfm_table(cleaned_rows)))
                        except Exception:
                            continue

                    # 2. Extract non-table text grouped by top coordinate
                    if table_bboxes:
                        try:
                            filtered_page = page.filter(
                                lambda obj: not (
                                    obj.get("object_type") == "char"
                                    and any(
                                        _point_in_bbox(
                                            (obj["x0"] + obj["x1"]) / 2.0,
                                            (obj["top"] + obj["bottom"]) / 2.0,
                                            tb,
                                        )
                                        for tb in table_bboxes
                                    )
                                )
                            )
                            words = filtered_page.extract_words(keep_blank_chars=False, use_text_flow=True) or []
                        except Exception:
                            words = []
                        if words:
                            lines: list[tuple[float, float, list[str]]] = []
                            for w in sorted(words, key=lambda x: (round(x["top"], 1), x["x0"])):
                                wt, wb, wtxt = w["top"], w["bottom"], w["text"]
                                if lines and abs(wt - lines[-1][0]) < 4.5:
                                    lines[-1][2].append(wtxt)
                                    lines[-1] = (lines[-1][0], max(lines[-1][1], wb), lines[-1][2])
                                else:
                                    lines.append((wt, wb, [wtxt]))
                            cur_top = None
                            cur_bottom = None
                            cur_lines: list[str] = []
                            for lt, lb, lw in lines:
                                line_str = " ".join(lw)
                                crosses_table = (
                                    cur_bottom is not None
                                    and any(cur_bottom <= tb[1] <= lt for tb in table_bboxes)
                                )
                                if cur_top is not None and (crosses_table or (lt - (cur_bottom or lt)) > 20):
                                    page_blocks.append((cur_top, "\n".join(cur_lines)))
                                    cur_top = lt
                                    cur_bottom = lb
                                    cur_lines = [line_str]
                                else:
                                    if cur_top is None:
                                        cur_top = lt
                                    cur_bottom = lb
                                    cur_lines.append(line_str)
                            if cur_top is not None and cur_lines:
                                page_blocks.append((cur_top, "\n".join(cur_lines)))
                    elif page_raw_text:
                        page_blocks.append((0.0, page_raw_text))

                    # 3. Embedded images (exact via pypdf BSD-3-Clause, or cropped via pypdfium2)
                    page_img_links: list[str] = []
                    if pypdf_reader is not None:
                        page_img_links = _extract_page_images_pypdf(
                            pypdf_reader, p_idx - 1, p_idx, dst, dst_root, asset_subdir
                        )
                        image_count += len(page_img_links)
                    if not page_img_links and pdfium_doc is not None and p_idx - 1 < len(pdfium_doc) and not is_low_text:
                        p_imgs = [
                            im for im in (page.images or [])
                            if (im.get("width", 0) or 0) >= 32 and (im.get("height", 0) or 0) >= 32
                        ]
                        if p_imgs:
                            try:
                                scale = 2.0
                                pil_page = pdfium_doc[p_idx - 1].render(scale=scale).to_pil()
                                pw, ph = pil_page.size
                                for im in p_imgs:
                                    x0 = max(0, int(im["x0"] * scale))
                                    y0 = max(0, int(im["top"] * scale))
                                    x1 = min(pw, int(im["x1"] * scale))
                                    y1 = min(ph, int(im["bottom"] * scale))
                                    if x1 - x0 < 32 or y1 - y0 < 32:
                                        continue
                                    crop = pil_page.crop((x0, y0, x1, y1))
                                    buf = io.BytesIO()
                                    crop.save(buf, format="PNG")
                                    fname = f"page{p_idx}_img{len(page_img_links) + 1}.png"
                                    link = save_asset(buf.getvalue(), asset_subdir, fname, dst, dst_root)
                                    image_count += 1
                                    page_img_links.append(f"![{fname}]({link})")
                            except Exception:
                                pass

                    # 4. Annotations & hyperlinks
                    annots_md: list[str] = []
                    for annot in (page.annots or []):
                        contents = annot.get("contents")
                        if contents and str(contents).strip():
                            annot_count += 1
                            annots_md.append(f"- 批注: {str(contents).strip()}")
                        uri = annot.get("uri")
                        if uri and str(uri).strip():
                            link_count += 1
                            annots_md.append(f"- 链接: <{str(uri).strip()}>")
                    for hl in (page.hyperlinks or []):
                        uri = hl.get("uri")
                        if uri and str(uri).strip():
                            line = f"- 链接: <{str(uri).strip()}>"
                            if line not in annots_md:
                                link_count += 1
                                annots_md.append(line)

                    page_sections = [f"## Page {p_idx}"]
                    for _, blk in sorted(page_blocks, key=lambda x: x[0]):
                        if blk.strip():
                            page_sections.append(blk.strip())
                    if page_img_links:
                        page_sections.append("\n\n".join(page_img_links))
                    if annots_md:
                        page_sections.append("### 页面批注与链接\n" + "\n".join(annots_md))

                    if is_low_text and (options.enable_ocr or use_vlm) and pdfium_doc is not None and p_idx - 1 < len(pdfium_doc):
                        page_sections.extend(_render_ocr_vlm_for_page(pdfium_doc, p_idx, options, use_vlm))

                    sections.append("\n\n".join(page_sections))
        except Exception as exc:
            pdfplumber_failed = True
            flags.append(f"pdfplumber_fallback({type(exc).__name__})")

        # pypdfium2 page-count & scanned_pdf fallback when pdfplumber fails or reports 0 pages
        if total_pages == 0 and pdfium_doc is not None:
            try:
                total_pages = len(pdfium_doc)
                if total_pages > 0:
                    extra_meta["page_count"] = total_pages
            except Exception:
                pass
        if total_pages == 0 and pypdf_reader is not None:
            try:
                total_pages = len(pypdf_reader.pages)
                if total_pages > 0:
                    extra_meta["page_count"] = total_pages
            except Exception:
                pass

        if (pdfplumber_failed or pdfplumber_pages == 0) and total_pages > 0:
            low_text_pages = list(range(1, total_pages + 1))
            # Try pypdf text extraction first before treating as pure scan
            for p_idx in range(1, total_pages + 1):
                page_sections = [f"## Page {p_idx}"]
                p_txt = ""
                if pypdf_reader is not None and p_idx - 1 < len(pypdf_reader.pages):
                    try:
                        p_txt = (pypdf_reader.pages[p_idx - 1].extract_text() or "").strip()
                    except Exception:
                        p_txt = ""
                if p_txt:
                    all_plain_text_len += len(re.sub(r"\s+", "", p_txt))
                    page_sections.append(p_txt)
                    if len(re.sub(r"\s+", "", p_txt)) >= 20 and p_idx in low_text_pages:
                        low_text_pages.remove(p_idx)
                if pypdf_reader is not None:
                    p_imgs = _extract_page_images_pypdf(
                        pypdf_reader, p_idx - 1, p_idx, dst, dst_root, asset_subdir
                    )
                    if p_imgs:
                        image_count += len(p_imgs)
                        page_sections.append("\n\n".join(p_imgs))
                if p_idx in low_text_pages and (options.enable_ocr or use_vlm) and pdfium_doc is not None:
                    page_sections.extend(_render_ocr_vlm_for_page(pdfium_doc, p_idx, options, use_vlm))
                sections.append("\n\n".join(page_sections))
    finally:
        if pdfium_doc is not None:
            try:
                pdfium_doc.close()
            except Exception:
                pass

    md_text = "\n\n".join(sections).strip()
    used_engine = "pdf-native"

    # Safety fallback: compare with markitdown if extracted text is suspiciously small
    if md_engine is not None and not low_text_pages:
        try:
            mk_res = md_engine.convert(str(src))  # type: ignore[attr-defined]
            mk_txt = (getattr(mk_res, "text_content", None) or str(mk_res)).strip()
            mk_len = len(re.sub(r"\s+", "", mk_txt))
            if mk_len > 200 and all_plain_text_len < mk_len * 0.5:
                md_text = mk_txt
                used_engine = "markitdown-fallback"
                flags.append("pdf_markitdown_fallback")
        except Exception:
            pass

    is_fully_scanned = (
        (total_pages > 0 and len(low_text_pages) == total_pages)
        or (all_plain_text_len < 30 and total_pages > 0)
        or (total_pages == 0 and all_plain_text_len < 30)
    )
    if is_fully_scanned:
        scanned_cnt = len(low_text_pages) or total_pages or 1
        flags.append(f"scanned_pdf({scanned_cnt}/{total_pages or '?'})")
    elif low_text_pages:
        flags.append(f"partial_scanned_pdf({len(low_text_pages)}/{total_pages or '?'})")

    if table_count:
        flags.append(f"tables({table_count})")
    if image_count:
        flags.append(f"embedded_media({image_count})")
    if annot_count:
        flags.append(f"pdf_annotations({annot_count})")
    if link_count:
        flags.append(f"hyperlinks({link_count})")

    note = used_engine + (f"; {', '.join(flags)}" if flags else "")
    return md_text, flags, note, extra_meta


def convert_pdf_rich(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
    md_engine: object | None,
    options: ConvertOptions,
) -> tuple[str, list[str], str, dict[str, object]]:
    """Route PDF conversion according to options.pdf_engine."""
    engine = (options.pdf_engine or "auto").lower()

    if engine == "markitdown":
        if md_engine is None:
            raise RuntimeError("markitdown is not installed")
        res = md_engine.convert(str(src))  # type: ignore[attr-defined]
        txt = getattr(res, "text_content", None) or str(res)
        return txt.strip(), [], "markitdown", {}

    if engine == "docling":
        res_d = _try_docling(src, dst, dst_root, asset_subdir)
        if res_d is None:
            raise RuntimeError("docling is not installed. Install with: pip install docling")
        return res_d

    if engine == "mineru":
        res_m = _try_mineru(src, dst, dst_root, asset_subdir)
        if res_m is None:
            raise RuntimeError("mineru/magic-pdf CLI not found on PATH")
        return res_m

    return _extract_native_pdf(src, dst, dst_root, asset_subdir, md_engine, options)
