"""High-fidelity native Excel converters (.xlsx/.xlsm/.xltx/.xltm via openpyxl, .xls via xlrd)."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
import re
import zipfile

from .common import (
    ConvertOptions,
    parse_ooxml_chart_xml,
    parse_ooxml_core_props,
    render_gfm_table,
    render_html_table,
    sanitize_filename,
    save_asset,
)


def _format_excel_value(val: object, num_fmt: str | None) -> str:
    if val is None:
        return ""
    if isinstance(val, datetime):
        if val.hour == 0 and val.minute == 0 and val.second == 0:
            return val.strftime("%Y-%m-%d")
        return val.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(val, bool):
        return str(val)
    if isinstance(val, (int, float)):
        nf = (num_fmt or "").strip()
        if "%" in nf:
            m = re.search(r"0\.(0+)%", nf)
            dec = len(m.group(1)) if m else 1
            return f"{val * 100:.{dec}f}%"
        for sym in ("¥", "￥", "$", "€", "£"):
            if sym in nf:
                dec = 2 if "." in nf else 0
                if "," in nf:
                    return f"{sym}{val:,.{dec}f}"
                return f"{sym}{val:.{dec}f}"
        if isinstance(val, float) and val.is_integer():
            if "," in nf:
                return f"{int(val):,}"
            return str(int(val))
        if isinstance(val, float):
            if "," in nf and "0.00" in nf:
                return f"{val:,.2f}"
            return f"{val:g}"
        if "," in nf:
            return f"{val:,}"
    return str(val)


def _extract_chart_data_md(chart: object) -> str:
    """Extract cached chart data table directly from openpyxl chart object."""
    ctype = type(chart).__name__
    ctitle = ""
    try:
        tx = getattr(getattr(chart, "title", None), "tx", None)
        if tx is not None:
            if tx.rich and tx.rich.p:
                tparts = []
                for p in tx.rich.p:
                    for r_el in (p.r or []):
                        if getattr(r_el, "t", None):
                            tparts.append(r_el.t)
                ctitle = "".join(tparts).strip()
            elif tx.strRef and tx.strRef.strCache:
                ctitle = " ".join(pt.v for pt in tx.strRef.strCache.pt if pt.v)
    except Exception:
        pass

    series_list: list[tuple[str, list[str], list[str], str]] = []
    for s_idx, ser in enumerate(getattr(chart, "series", []), start=1):
        sname = f"系列{s_idx}"
        try:
            if ser.tx and ser.tx.v:
                sname = str(ser.tx.v).strip()
            elif ser.tx and ser.tx.strRef and ser.tx.strRef.strCache and ser.tx.strRef.strCache.pt:
                sname = str(ser.tx.strRef.strCache.pt[0].v).strip()
        except Exception:
            pass
        cats: list[str] = []
        try:
            if ser.cat and ser.cat.strRef and ser.cat.strRef.strCache:
                cats = [str(pt.v or "") for pt in ser.cat.strRef.strCache.pt]
            elif ser.cat and ser.cat.numRef and ser.cat.numRef.numCache:
                cats = [str(pt.v or "") for pt in ser.cat.numRef.numCache.pt]
        except Exception:
            pass
        vals: list[str] = []
        s_ref = ""
        try:
            if ser.val and ser.val.numRef:
                s_ref = ser.val.numRef.f or ""
                if ser.val.numRef.numCache:
                    vals = [str(pt.v or "") for pt in ser.val.numRef.numCache.pt]
        except Exception:
            pass
        series_list.append((sname, cats, vals, s_ref))

    title_lbl = f"「{ctitle}」" if ctitle else "图表"
    header = f"#### {title_lbl}（类型: `{ctype}`）"
    if not series_list:
        return header

    has_cached = any(s[2] for s in series_list)
    if has_cached:
        cats_ref = next((s[1] for s in series_list if s[1]), [])
        max_len = max([len(cats_ref)] + [len(s[2]) for s in series_list])
        rows = [["类别"] + [s[0] for s in series_list]]
        for i in range(max_len):
            cat_lbl = cats_ref[i] if i < len(cats_ref) else f"#{i + 1}"
            rows.append([cat_lbl] + [s[2][i] if i < len(s[2]) else "" for s in series_list])
        refs = ", ".join(f"{s[0]}={s[3]}" for s in series_list if s[3])
        ref_line = f"\n\n> 数据引用: {refs}" if refs else ""
        return f"{header}\n\n{render_gfm_table(rows)}{ref_line}"

    refs_desc = ", ".join(
        f"{s[0]}({s[3]})" if s[3] else s[0] for s in series_list
    )
    return f"- {title_lbl}（类型: `{ctype}`，数据引用: {refs_desc}）"


def convert_xlsx_rich(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
    options: ConvertOptions,
) -> tuple[str, list[str], str, dict[str, object]]:
    """Native openpyxl parser keeping formulas, cached values, hyperlinks, merged cells, comments, hidden cols/rows/sheets, images & charts."""
    import openpyxl  # type: ignore
    from openpyxl.utils import get_column_letter  # type: ignore

    extra_meta: dict[str, object] = {}
    try:
        with zipfile.ZipFile(src, "r") as zf:
            extra_meta.update(parse_ooxml_core_props(zf))
            chart_xml_names = sorted(
                n for n in zf.namelist() if re.match(r"^xl/charts/chart\d*\.xml$", n)
            )
            raw_chart_xmls = {n: zf.read(n) for n in chart_xml_names}
    except Exception:
        raw_chart_xmls = {}

    wb_f = openpyxl.load_workbook(str(src), data_only=False)
    wb_v = openpyxl.load_workbook(str(src), data_only=True)
    flags: list[str] = []
    hidden_sheets: list[str] = []
    total_hidden_rows = 0
    total_hidden_cols = 0
    total_uncached = 0
    total_formulas = 0
    total_comments = 0
    total_hyperlinks = 0
    total_images = 0
    total_charts = 0
    merged_sheets = 0

    sections: list[str] = [f"# {src.stem}"]
    extra_meta["sheet_count"] = len(wb_f.sheetnames)
    try:
        for sheet_name in wb_f.sheetnames:
            ws_f = wb_f[sheet_name]
            ws_v = wb_v[sheet_name]
            is_hidden = ws_f.sheet_state != "visible"
            if is_hidden:
                hidden_sheets.append(sheet_name)
                sections.append(f"## {sheet_name} [隐藏工作表]")
            else:
                sections.append(f"## {sheet_name}")

            max_r = ws_f.max_row or 0
            max_c = ws_f.max_column or 0
            if max_r == 0 or max_c == 0:
                sections.append("_（空工作表）_")
                continue

            # Trim completely empty trailing rows/cols
            actual_max_r = 0
            actual_max_c = 0
            for r in range(1, max_r + 1):
                for c in range(1, max_c + 1):
                    cell = ws_f.cell(r, c)
                    if cell.value is not None or cell.comment is not None or cell.hyperlink is not None:
                        if r > actual_max_r:
                            actual_max_r = r
                        if c > actual_max_c:
                            actual_max_c = c
            if actual_max_r == 0 or actual_max_c == 0:
                sections.append("_（空工作表）_")
                continue

            # Hidden columns check
            hidden_cols_letters: list[str] = []
            for c in range(1, actual_max_c + 1):
                col_letter = get_column_letter(c)
                if ws_f.column_dimensions.get(col_letter) and ws_f.column_dimensions[col_letter].hidden:
                    hidden_cols_letters.append(col_letter)
                    total_hidden_cols += 1
            if hidden_cols_letters:
                sections.append(f"> 隐藏列: `{', '.join(hidden_cols_letters)}`")

            # Merged cell map
            merge_top_left: dict[tuple[int, int], tuple[int, int]] = {}
            merge_skip: set[tuple[int, int]] = set()
            has_merge = len(ws_f.merged_cells.ranges) > 0
            if has_merge:
                merged_sheets += 1
                for rng in ws_f.merged_cells.ranges:
                    if rng.min_row > actual_max_r or rng.min_col > actual_max_c:
                        continue
                    rs = min(rng.max_row, actual_max_r) - rng.min_row + 1
                    cs = min(rng.max_col, actual_max_c) - rng.min_col + 1
                    merge_top_left[(rng.min_row, rng.min_col)] = (rs, cs)
                    for rr in range(rng.min_row, rng.min_row + rs):
                        for cc in range(rng.min_col, rng.min_col + cs):
                            if (rr, cc) != (rng.min_row, rng.min_col):
                                merge_skip.add((rr, cc))

            formulas_list: list[str] = []
            comments_list: list[str] = []
            grid: list[list[dict]] = []
            row_limit = actual_max_r if options.max_rows <= 0 else min(actual_max_r, options.max_rows)

            for r in range(1, row_limit + 1):
                row_hidden = bool(ws_f.row_dimensions[r].hidden)
                if row_hidden:
                    total_hidden_rows += 1
                row_cells: list[dict] = []
                for c in range(1, actual_max_c + 1):
                    cell_f = ws_f.cell(r, c)
                    cell_v = ws_v.cell(r, c)
                    coord = f"{get_column_letter(c)}{r}"

                    if cell_f.comment and cell_f.comment.text:
                        total_comments += 1
                        author = cell_f.comment.author or ""
                        atxt = f"（{author}）" if author else ""
                        comments_list.append(f"- `{coord}`{atxt}: {cell_f.comment.text.strip()}")

                    if (r, c) in merge_skip:
                        continue

                    raw_val = cell_f.value
                    cached_val = cell_v.value
                    if isinstance(raw_val, str) and raw_val.startswith("="):
                        total_formulas += 1
                        if cached_val is None:
                            total_uncached += 1
                            disp = raw_val
                            formulas_list.append(f"- `{coord}`: `{raw_val}`（无缓存值）")
                        else:
                            fmt_val = _format_excel_value(cached_val, cell_f.number_format)
                            disp = fmt_val
                            formulas_list.append(f"- `{coord}`: `{raw_val}` → `{fmt_val}`")
                    else:
                        disp = _format_excel_value(raw_val, cell_f.number_format)

                    # Preserve cell hyperlink
                    hl = cell_f.hyperlink
                    if hl is not None:
                        target = hl.target or (f"#{hl.location}" if hl.location else "")
                        if target:
                            total_hyperlinks += 1
                            label = disp or target
                            disp = f"[{label}]({target})" if not has_merge else f"{label} ({target})"

                    if row_hidden and c == 1:
                        disp = f"[隐藏行] {disp}" if disp else "[隐藏行]"

                    rs, cs = merge_top_left.get((r, c), (1, 1))
                    row_cells.append({"text": disp, "rowspan": rs, "colspan": cs})
                grid.append(row_cells)

            if has_merge:
                sections.append(render_html_table(grid, first_row_header=True))
            else:
                sections.append(render_gfm_table([[c["text"] for c in row] for row in grid]))

            if actual_max_r > row_limit:
                sections.append(
                    f"> 警告：本工作表共 {actual_max_r} 行，已截断至前 {row_limit} 行（可通过 `--max-rows 0` 取消上限）。"
                )
                flags.append(f"truncated_rows({sheet_name}:{actual_max_r})")

            if formulas_list:
                sections.append("### 单元格公式\n" + "\n".join(formulas_list))
            if comments_list:
                sections.append("### 单元格批注\n" + "\n".join(comments_list))

            ws_imgs = getattr(ws_f, "_images", [])
            if ws_imgs:
                img_lines = ["### 内嵌图片"]
                for i_idx, img in enumerate(ws_imgs, start=1):
                    try:
                        img_data = img._data()
                        fmt = getattr(img, "format", "png") or "png"
                        fname = f"{sanitize_filename(sheet_name)}_img{i_idx}.{fmt.lower()}"
                        link = save_asset(img_data, asset_subdir, fname, dst, dst_root)
                        total_images += 1
                        img_lines.append(f"- ![{fname}]({link})")
                    except Exception:
                        img_lines.append(f"- （图片 {i_idx} 提取失败）")
                sections.append("\n".join(img_lines))

            ws_charts = getattr(ws_f, "_charts", [])
            if ws_charts:
                ch_lines = ["### 嵌入式图表"]
                for ch in ws_charts:
                    total_charts += 1
                    ch_lines.append(_extract_chart_data_md(ch))
                sections.append("\n\n".join(ch_lines))
        # If openpyxl didn't expose chart caches but raw chart XML exists, append summary
        if total_charts == 0 and raw_chart_xmls:
            ch_blocks = ["## 嵌入式图表 (Charts)"]
            for cxml in raw_chart_xmls.values():
                cmd = parse_ooxml_chart_xml(cxml)
                if cmd:
                    total_charts += 1
                    ch_blocks.append(cmd)
            if total_charts:
                sections.append("\n\n".join(ch_blocks))
    finally:
        wb_f.close()
        wb_v.close()

    if hidden_sheets:
        flags.append(f"hidden_sheets({len(hidden_sheets)})")
    if total_hidden_rows:
        flags.append(f"hidden_rows({total_hidden_rows})")
    if total_hidden_cols:
        flags.append(f"hidden_cols({total_hidden_cols})")
    if total_uncached:
        flags.append(f"uncached_formulas({total_uncached})")
    if total_formulas:
        flags.append(f"formulas({total_formulas})")
    if total_hyperlinks:
        flags.append(f"hyperlinks({total_hyperlinks})")
    if total_comments:
        flags.append(f"comments({total_comments})")
    if total_images:
        flags.append(f"embedded_media({total_images})")
    if total_charts:
        flags.append(f"charts({total_charts})")
    if merged_sheets:
        flags.append(f"merged_tables({merged_sheets})")

    note = "xlsx-native" + (f"; {', '.join(flags)}" if flags else "")
    return "\n\n".join(sections), flags, note, extra_meta


def convert_xls_rich(
    src: Path,
    options: ConvertOptions,
) -> tuple[str, list[str], str, dict[str, object]]:
    """Native xlrd parser for legacy .xls preserving hidden sheets, merged cells, comments, dates & errors."""
    import xlrd  # type: ignore

    wb = xlrd.open_workbook(str(src), formatting_info=True)
    flags: list[str] = []
    hidden_sheets = 0
    merged_sheets = 0
    total_comments = 0
    extra_meta: dict[str, object] = {"sheet_count": wb.nsheets}
    sections: list[str] = [f"# {src.stem}"]

    for s_idx in range(wb.nsheets):
        sh = wb.sheet_by_index(s_idx)
        is_hidden = getattr(sh, "visibility", 0) != 0
        if is_hidden:
            hidden_sheets += 1
            sections.append(f"## {sh.name} [隐藏工作表]")
        else:
            sections.append(f"## {sh.name}")

        if sh.nrows == 0 or sh.ncols == 0:
            sections.append("_（空工作表）_")
            continue

        row_limit = sh.nrows if options.max_rows <= 0 else min(sh.nrows, options.max_rows)
        has_merge = bool(getattr(sh, "merged_cells", []))
        merge_top_left: dict[tuple[int, int], tuple[int, int]] = {}
        merge_skip: set[tuple[int, int]] = set()
        if has_merge:
            merged_sheets += 1
            for rlo, rhi, clo, chi in sh.merged_cells:
                if rlo >= row_limit:
                    continue
                eff_rhi = min(rhi, row_limit)
                merge_top_left[(rlo, clo)] = (eff_rhi - rlo, chi - clo)
                for rr in range(rlo, eff_rhi):
                    for cc in range(clo, chi):
                        if (rr, cc) != (rlo, clo):
                            merge_skip.add((rr, cc))

        grid: list[list[dict]] = []
        for r in range(row_limit):
            row_cells: list[dict] = []
            for c in range(sh.ncols):
                if (r, c) in merge_skip:
                    continue
                cell = sh.cell(r, c)
                disp = _format_xlrd_cell(cell, wb.datemode, xlrd)
                rs, cs = merge_top_left.get((r, c), (1, 1))
                row_cells.append({"text": disp, "rowspan": rs, "colspan": cs})
            grid.append(row_cells)

        if has_merge:
            sections.append(render_html_table(grid, first_row_header=True))
        else:
            sections.append(render_gfm_table([[c["text"] for c in row] for row in grid]))

        if sh.nrows > row_limit:
            sections.append(f"> 警告：本工作表共 {sh.nrows} 行，已截断至前 {row_limit} 行。")
            flags.append(f"truncated_rows({sh.name}:{sh.nrows})")

        note_map = getattr(sh, "cell_note_map", {}) or {}
        if note_map:
            c_lines = ["### 单元格批注"]
            for (nr, nc), note_obj in sorted(note_map.items()):
                ntxt = (getattr(note_obj, "text", "") or "").strip()
                if ntxt:
                    total_comments += 1
                    col_lbl = _col_idx_to_letter(nc)
                    c_lines.append(f"- `{col_lbl}{nr + 1}`: {ntxt}")
            if len(c_lines) > 1:
                sections.append("\n".join(c_lines))

    if hidden_sheets:
        flags.append(f"hidden_sheets({hidden_sheets})")
    if merged_sheets:
        flags.append(f"merged_tables({merged_sheets})")
    if total_comments:
        flags.append(f"comments({total_comments})")

    note = "xls-native" + (f"; {', '.join(flags)}" if flags else "")
    return "\n\n".join(sections), flags, note, extra_meta


def _col_idx_to_letter(idx: int) -> str:
    res = ""
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def _format_xlrd_cell(cell: object, datemode: int, xlrd_mod: object) -> str:
    ctype = cell.ctype  # type: ignore[attr-defined]
    val = cell.value  # type: ignore[attr-defined]
    if ctype in (xlrd_mod.XL_CELL_EMPTY, xlrd_mod.XL_CELL_BLANK):  # type: ignore[attr-defined]
        return ""
    if ctype == xlrd_mod.XL_CELL_DATE:  # type: ignore[attr-defined]
        try:
            dt = xlrd_mod.xldate_as_datetime(val, datemode)  # type: ignore[attr-defined]
            if dt.hour == 0 and dt.minute == 0 and dt.second == 0:
                return dt.strftime("%Y-%m-%d")
            return dt.strftime("%Y-%m-%d %H:%M:%S")
        except Exception:
            return str(val)
    if ctype == xlrd_mod.XL_CELL_BOOLEAN:  # type: ignore[attr-defined]
        return "TRUE" if val else "FALSE"
    if ctype == xlrd_mod.XL_CELL_ERROR:  # type: ignore[attr-defined]
        err_map = getattr(xlrd_mod, "error_text_from_code", {})
        return str(err_map.get(val, f"#ERR({val})"))
    if ctype == xlrd_mod.XL_CELL_NUMBER:  # type: ignore[attr-defined]
        if isinstance(val, float) and val.is_integer():
            return str(int(val))
        return f"{val:g}"
    return str(val).strip()
