"""Native converters for structured formats: .ipynb, .xmind, SQLite, .ics, .vcf, .opml/.rss/.atom, subtitles, images & audio."""

from __future__ import annotations

import base64
from pathlib import Path
import quopri
import re
import sqlite3
import json
import xml.etree.ElementTree as ET
import zipfile

from .common import (
    ConvertOptions,
    pick_fence,
    read_text_with_fallback,
    render_gfm_table,
    save_asset,
    strip_ansi,
    try_ocr_image,
    try_vlm_describe,
)


# ---------------------------------------------------------------------------
# Jupyter Notebook (.ipynb)
# ---------------------------------------------------------------------------

def convert_ipynb(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
) -> tuple[str, list[str], str, dict[str, object]]:
    data = json.loads(read_text_with_fallback(src))
    lang = data.get("metadata", {}).get("kernelspec", {}).get("language", "python")
    extra_meta: dict[str, object] = {"notebook_language": lang, "cell_count": len(data.get("cells", []))}
    flags: list[str] = []
    output_count = 0
    error_count = 0
    img_count = 0
    parts: list[str] = [f"# {src.name}"]

    for c_idx, cell in enumerate(data.get("cells", []), start=1):
        ctype = cell.get("cell_type", "")
        source = "".join(cell.get("source", []))
        exec_cnt = cell.get("execution_count")
        tags = cell.get("metadata", {}).get("tags") or []
        tag_comment = f" [tags: {', '.join(tags)}]" if tags else ""

        if source.strip():
            if ctype == "markdown":
                md_src = source.rstrip()
                attachments = cell.get("attachments", {})
                if isinstance(attachments, dict):
                    for att_name, mime_dict in attachments.items():
                        if isinstance(mime_dict, dict):
                            for _, b64 in mime_dict.items():
                                try:
                                    blob = base64.b64decode("".join(b64) if isinstance(b64, list) else str(b64))
                                    link = save_asset(blob, asset_subdir, att_name, dst, dst_root)
                                    md_src = md_src.replace(f"attachment:{att_name}", link)
                                    img_count += 1
                                except Exception:
                                    pass
                parts.append(md_src)
            elif ctype == "code":
                fence = pick_fence(source)
                label = f"In [{exec_cnt}]" if exec_cnt is not None else f"Cell {c_idx}"
                parts.append(f"<!-- {label}{tag_comment} -->\n{fence}{lang}\n{source.rstrip()}\n{fence}")
            else:
                fence = pick_fence(source)
                parts.append(f"{fence}text\n{source.rstrip()}\n{fence}")

        for o_idx, out in enumerate(cell.get("outputs", []), start=1):
            otype = out.get("output_type", "")
            output_count += 1
            if otype == "stream":
                sname = out.get("name", "stdout")
                stxt = "".join(out.get("text", [])).rstrip()
                if stxt:
                    fence = pick_fence(stxt)
                    parts.append(f"**Output ({sname}):**\n\n{fence}text\n{stxt}\n{fence}")
            elif otype in {"execute_result", "display_data"}:
                odata = out.get("data", {})
                if not isinstance(odata, dict):
                    continue
                if "image/png" in odata:
                    img_count += 1
                    b64 = odata["image/png"]
                    blob = base64.b64decode("".join(b64) if isinstance(b64, list) else str(b64))
                    fname = f"cell{c_idx}_out{o_idx}.png"
                    parts.append(f"![{fname}]({save_asset(blob, asset_subdir, fname, dst, dst_root)})")
                elif "image/jpeg" in odata:
                    img_count += 1
                    b64 = odata["image/jpeg"]
                    blob = base64.b64decode("".join(b64) if isinstance(b64, list) else str(b64))
                    fname = f"cell{c_idx}_out{o_idx}.jpg"
                    parts.append(f"![{fname}]({save_asset(blob, asset_subdir, fname, dst, dst_root)})")
                elif "image/svg+xml" in odata:
                    img_count += 1
                    svg_raw = odata["image/svg+xml"]
                    svg_str = "".join(svg_raw) if isinstance(svg_raw, list) else str(svg_raw)
                    fname = f"cell{c_idx}_out{o_idx}.svg"
                    parts.append(f"![{fname}]({save_asset(svg_str.encode('utf-8'), asset_subdir, fname, dst, dst_root)})")

                if "text/markdown" in odata:
                    m_raw = odata["text/markdown"]
                    m_str = "".join(m_raw) if isinstance(m_raw, list) else str(m_raw)
                    if m_str.strip():
                        parts.append(m_str.strip())
                elif "text/latex" in odata:
                    l_raw = odata["text/latex"]
                    l_str = "".join(l_raw) if isinstance(l_raw, list) else str(l_raw)
                    if l_str.strip():
                        parts.append(l_str.strip())
                elif "text/html" in odata:
                    h_raw = odata["text/html"]
                    h_str = "".join(h_raw) if isinstance(h_raw, list) else str(h_raw)
                    if h_str.strip():
                        parts.append(h_str.strip())
                elif "application/json" in odata:
                    j_str = json.dumps(odata["application/json"], ensure_ascii=False, indent=2)
                    fence = pick_fence(j_str)
                    parts.append(f"**Output (JSON):**\n\n{fence}json\n{j_str}\n{fence}")
                elif "text/plain" in odata:
                    p_raw = odata["text/plain"]
                    p_str = "".join(p_raw) if isinstance(p_raw, list) else str(p_raw)
                    if p_str.strip():
                        fence = pick_fence(p_str)
                        parts.append(f"**Output:**\n\n{fence}text\n{p_str.rstrip()}\n{fence}")
            elif otype == "error":
                error_count += 1
                ename = out.get("ename", "Error")
                evalue = out.get("evalue", "")
                tb = "\n".join(strip_ansi(line) for line in out.get("traceback", []))
                err_body = tb.strip() or f"{ename}: {evalue}"
                fence = pick_fence(err_body)
                parts.append(f"**Error ({ename}):**\n\n{fence}text\n{err_body}\n{fence}")

    if output_count:
        flags.append(f"outputs({output_count})")
    if error_count:
        flags.append(f"tracebacks({error_count})")
    if img_count:
        flags.append(f"embedded_media({img_count})")

    note = "ipynb-native" + (f"; {', '.join(flags)}" if flags else "")
    return "\n\n".join(parts), flags, note, extra_meta


# ---------------------------------------------------------------------------
# XMind (.xmind) — with resources/* image extraction & realHTML notes fallback
# ---------------------------------------------------------------------------

def convert_xmind(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
) -> tuple[str, list[str], str, dict[str, object]]:
    lines: list[str] = [f"# {src.stem}", ""]
    flags: list[str] = []
    rel_count = 0
    note_count = 0
    label_count = 0
    marker_count = 0
    callout_count = 0
    detached_count = 0
    img_count = 0
    res_links: dict[str, str] = {}

    with zipfile.ZipFile(src, "r") as zf:
        names = set(zf.namelist())
        for nm in sorted(names):
            if nm.startswith("resources/") and not nm.endswith("/"):
                link = save_asset(zf.read(nm), asset_subdir, Path(nm).name, dst, dst_root)
                res_links[nm] = link
                img_count += 1

        def resolve_res(src_ref: str) -> str | None:
            clean = re.sub(r"^xap:", "", src_ref.strip()).lstrip("/")
            if clean in res_links:
                return res_links[clean]
            return None

        def render_json_topic(topic: dict, depth: int, id_map: dict[str, str], prefix_tag: str = "") -> None:
            nonlocal note_count, label_count, marker_count, callout_count, detached_count
            tid = topic.get("id")
            title = (topic.get("title") or "").strip()
            if tid and title:
                id_map[tid] = title

            labels = topic.get("labels") or []
            markers = [
                m.get("markerId", "")
                for m in (topic.get("markers") or [])
                if isinstance(m, dict) and m.get("markerId")
            ]
            href = (topic.get("href") or "").strip()
            if labels:
                label_count += len(labels)
            if markers:
                marker_count += len(markers)

            meta_badges: list[str] = []
            if prefix_tag:
                meta_badges.append(f"[{prefix_tag}]")
            if labels:
                meta_badges.append("[" + ", ".join(f"标签:{lb}" for lb in labels) + "]")
            if markers:
                meta_badges.append("[" + ", ".join(f"图标:{mk}" for mk in markers) + "]")
            badge_str = (" " + " ".join(meta_badges)) if meta_badges else ""
            title_display = f"[{title}]({href})" if (href and title) else (title or href)

            if title_display or badge_str:
                if depth == 0:
                    lines.append(f"## {title_display}{badge_str}")
                    lines.append("")
                else:
                    indent = "  " * (depth - 1)
                    lines.append(f"{indent}- {title_display}{badge_str}")

            img_obj = topic.get("image")
            if isinstance(img_obj, dict) and img_obj.get("src"):
                link = resolve_res(str(img_obj["src"]))
                if link:
                    indent = "  " * max(depth, 0)
                    lines.append(f"{indent}![{Path(str(img_obj['src'])).name}]({link})")

            notes_obj = topic.get("notes")
            notes_text = ""
            if isinstance(notes_obj, dict):
                plain = notes_obj.get("plain")
                if isinstance(plain, dict):
                    notes_text = (plain.get("content") or "").strip()
                if not notes_text:
                    rh = notes_obj.get("realHTML")
                    if isinstance(rh, dict) and rh.get("content"):
                        notes_text = re.sub(r"<[^>]+>", " ", str(rh["content"])).strip()
            if notes_text:
                note_count += 1
                indent = "  " * max(depth, 0)
                for nl in notes_text.splitlines():
                    lines.append(f"{indent}> {nl}")

            children = topic.get("children", {})
            if isinstance(children, dict):
                for child in children.get("attached", []):
                    render_json_topic(child, depth + 1, id_map)
                for child in children.get("detached", []):
                    detached_count += 1
                    render_json_topic(child, depth + 1, id_map, prefix_tag="自由主题")
                for child in children.get("callout", []):
                    callout_count += 1
                    render_json_topic(child, depth + 1, id_map, prefix_tag="标注")
                for child in children.get("summary", []):
                    render_json_topic(child, depth + 1, id_map, prefix_tag="概要")

        def render_xml_topic(elem: ET.Element, depth: int, ns: str, id_map: dict[str, str], prefix_tag: str = "") -> None:
            nonlocal note_count, label_count, marker_count, detached_count
            tid = elem.attrib.get("id", "")
            title_el = elem.find(f"{ns}title")
            title = (title_el.text or "").strip() if title_el is not None else ""
            if tid and title:
                id_map[tid] = title

            labels = [(lb.text or "").strip() for lb in elem.findall(f"{ns}labels/{ns}label") if (lb.text or "").strip()]
            markers = [mr.attrib.get("marker-id", "") for mr in elem.findall(f"{ns}marker-refs/{ns}marker-ref") if mr.attrib.get("marker-id")]
            if labels:
                label_count += len(labels)
            if markers:
                marker_count += len(markers)

            meta_badges: list[str] = []
            if prefix_tag:
                meta_badges.append(f"[{prefix_tag}]")
            if labels:
                meta_badges.append("[" + ", ".join(f"标签:{lb}" for lb in labels) + "]")
            if markers:
                meta_badges.append("[" + ", ".join(f"图标:{mk}" for mk in markers) + "]")
            badge_str = (" " + " ".join(meta_badges)) if meta_badges else ""
            href = elem.attrib.get("{http://www.w3.org/1999/xlink}href", "").strip()
            title_display = f"[{title}]({href})" if (href and title) else (title or href)

            if title_display or badge_str:
                if depth == 0:
                    lines.append(f"## {title_display}{badge_str}")
                    lines.append("")
                else:
                    indent = "  " * (depth - 1)
                    lines.append(f"{indent}- {title_display}{badge_str}")

            plain_note_el = elem.find(f"{ns}notes/{ns}plain")
            if plain_note_el is not None and (plain_note_el.text or "").strip():
                note_count += 1
                indent = "  " * max(depth, 0)
                for nl in plain_note_el.text.strip().splitlines():  # type: ignore[union-attr]
                    lines.append(f"{indent}> {nl}")

            children_el = elem.find(f"{ns}children")
            if children_el is not None:
                for topics_el in children_el.findall(f"{ns}topics"):
                    ttype = topics_el.attrib.get("type", "attached")
                    tag = "自由主题" if ttype == "detached" else ("概要" if ttype == "summary" else "")
                    for sub in topics_el.findall(f"{ns}topic"):
                        if ttype == "detached":
                            detached_count += 1
                        render_xml_topic(sub, depth + 1, ns, id_map, prefix_tag=tag)

        if "content.json" in names:
            sheets = json.loads(zf.read("content.json").decode("utf-8"))
            for sheet in sheets:
                id_map: dict[str, str] = {}
                sheet_title = (sheet.get("title") or "").strip()
                if sheet_title:
                    lines.append(f"<!-- Sheet: {sheet_title} -->")
                root_topic = sheet.get("rootTopic")
                if isinstance(root_topic, dict):
                    render_json_topic(root_topic, 0, id_map)
                rels = sheet.get("relationships") or []
                if rels:
                    lines.append("")
                    lines.append("### 关联关系 (Relationships)")
                    for rel in rels:
                        rel_count += 1
                        end1 = id_map.get(rel.get("end1Id", ""), rel.get("end1Id", "?"))
                        end2 = id_map.get(rel.get("end2Id", ""), rel.get("end2Id", "?"))
                        rtitle = (rel.get("title") or "").strip()
                        lbl = f"（{rtitle}）" if rtitle else ""
                        lines.append(f"- {end1} → {end2}{lbl}")
                lines.append("")
        elif "content.xml" in names:
            root = ET.fromstring(zf.read("content.xml"))
            ns = root.tag.split("}")[0] + "}" if root.tag.startswith("{") else ""
            for sheet in root.findall(f"{ns}sheet"):
                id_map = {}
                stitle_el = sheet.find(f"{ns}title")
                if stitle_el is not None and (stitle_el.text or "").strip():
                    lines.append(f"<!-- Sheet: {stitle_el.text.strip()} -->")
                topic = sheet.find(f"{ns}topic")
                if topic is not None:
                    render_xml_topic(topic, 0, ns, id_map)
                rels_el = sheet.find(f"{ns}relationships")
                if rels_el is not None:
                    rel_items = rels_el.findall(f"{ns}relationship")
                    if rel_items:
                        lines.append("")
                        lines.append("### 关联关系 (Relationships)")
                        for rel in rel_items:
                            rel_count += 1
                            e1 = id_map.get(rel.attrib.get("end1", ""), rel.attrib.get("end1", "?"))
                            e2 = id_map.get(rel.attrib.get("end2", ""), rel.attrib.get("end2", "?"))
                            t_el = rel.find(f"{ns}title")
                            rtitle = (t_el.text or "").strip() if t_el is not None else ""
                            lbl = f"（{rtitle}）" if rtitle else ""
                            lines.append(f"- {e1} → {e2}{lbl}")
                lines.append("")
        else:
            raise ValueError("Unsupported .xmind structure (missing content.json/xml)")

    if note_count:
        flags.append(f"notes({note_count})")
    if label_count:
        flags.append(f"labels({label_count})")
    if marker_count:
        flags.append(f"markers({marker_count})")
    if callout_count:
        flags.append(f"callouts({callout_count})")
    if detached_count:
        flags.append(f"detached({detached_count})")
    if rel_count:
        flags.append(f"relationships({rel_count})")
    if img_count:
        flags.append(f"embedded_media({img_count})")

    note = "xmind-native" + (f"; {', '.join(flags)}" if flags else "")
    return "\n".join(lines).rstrip(), flags, note, {}


# ---------------------------------------------------------------------------
# SQLite read-only schema + rows dump
# ---------------------------------------------------------------------------

def convert_sqlite_db(
    src: Path,
    options: ConvertOptions,
) -> tuple[str, list[str], str, dict[str, object]]:
    uri = f"file:{src.resolve().as_posix()}?mode=ro"
    flags: list[str] = []
    sections: list[str] = [f"# {src.name}"]
    extra_meta: dict[str, object] = {}

    conn = sqlite3.connect(uri, uri=True)
    try:
        cur = conn.cursor()
        cur.execute("SELECT type, name, sql FROM sqlite_master WHERE name NOT LIKE 'sqlite_%' ORDER BY type, name")
        objects = cur.fetchall()
        tables = [(n, s) for t, n, s in objects if t == "table"]
        views = [(n, s) for t, n, s in objects if t == "view"]
        indexes = [(n, s) for t, n, s in objects if t == "index" and s]
        extra_meta["table_count"] = len(tables)
        extra_meta["view_count"] = len(views)

        if views:
            v_lines = ["## 视图 (Views)"]
            for vname, vsql in views:
                v_lines.append(f"### `{vname}`\n\n```sql\n{vsql}\n```")
            sections.append("\n\n".join(v_lines))

        if indexes:
            i_lines = ["## 索引 (Indexes)", "```sql"] + [f"{isql};" for _, isql in indexes] + ["```"]
            sections.append("\n".join(i_lines))

        for tname, tsql in tables:
            sections.append(f"## 表：`{tname}`")
            if tsql:
                sections.append(f"```sql\n{tsql}\n```")
            safe_t = tname.replace('"', '""')
            cur.execute(f'SELECT COUNT(*) FROM "{safe_t}"')
            total_rows = int(cur.fetchone()[0])
            row_limit = total_rows if options.max_rows <= 0 else min(total_rows, options.max_rows)
            cur.execute(f'SELECT * FROM "{safe_t}" LIMIT {row_limit}')
            cols = [desc[0] for desc in (cur.description or [])]
            raw_rows = cur.fetchall()
            if cols and raw_rows:
                str_rows = [cols]
                for rr in raw_rows:
                    str_rows.append([
                        f"<BLOB {len(v)} bytes>" if isinstance(v, (bytes, bytearray)) else ("" if v is None else str(v))
                        for v in rr
                    ])
                sections.append(f"_共 {total_rows:,} 行（显示 {len(raw_rows):,} 行）_\n\n{render_gfm_table(str_rows)}")
            elif cols:
                sections.append(f"_空表（列：{', '.join(cols)}）_")
            if total_rows > row_limit:
                flags.append(f"truncated_rows({tname}:{total_rows})")
                sections.append(f"> 警告：表 `{tname}` 共 {total_rows:,} 行，已截断至前 {row_limit:,} 行。")
    finally:
        conn.close()

    note = f"sqlite-native (tables={len(tables)})"
    return "\n\n".join(sections), flags, note, extra_meta


# ---------------------------------------------------------------------------
# Calendar (.ics) & Contacts (.vcf)
# ---------------------------------------------------------------------------

def _unfold_rfc_lines(text: str) -> list[str]:
    unfolded: list[str] = []
    for raw_line in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        if raw_line.startswith((" ", "\t")) and unfolded:
            unfolded[-1] += raw_line[1:]
        else:
            unfolded.append(raw_line)
    return unfolded


def convert_ics(src: Path) -> tuple[str, list[str], str, dict[str, object]]:
    lines = _unfold_rfc_lines(read_text_with_fallback(src))
    items: list[tuple[str, list[tuple[str, str]]]] = []
    cur_kind = ""
    cur_props: list[tuple[str, str]] = []
    for ln in lines:
        if ln.startswith("BEGIN:") and ln[6:].strip() in {"VEVENT", "VTODO", "VJOURNAL"}:
            cur_kind = ln[6:].strip()
            cur_props = []
        elif ln.startswith("END:") and ln[4:].strip() == cur_kind:
            items.append((cur_kind, cur_props))
            cur_kind = ""
        elif cur_kind and ":" in ln:
            k_raw, val = ln.split(":", 1)
            key = k_raw.split(";", 1)[0].upper()
            val = val.replace("\\n", "\n").replace("\\,", ",").replace("\\;", ";").strip()
            cur_props.append((key, val))

    sections = [f"# {src.stem}"]
    for idx, (kind, props) in enumerate(items, start=1):
        pmap: dict[str, list[str]] = {}
        for k, v in props:
            if v:
                pmap.setdefault(k, []).append(v)
        title = (pmap.get("SUMMARY") or [f"{kind} #{idx}"])[0]
        blk = [f"## [{kind}] {title}"]
        for lbl, key in (
            ("开始", "DTSTART"),
            ("结束", "DTEND"),
            ("截止", "DUE"),
            ("地点", "LOCATION"),
            ("状态", "STATUS"),
            ("组织者", "ORGANIZER"),
            ("参与者", "ATTENDEE"),
            ("重复规则", "RRULE"),
            ("链接", "URL"),
            ("描述", "DESCRIPTION"),
        ):
            vals = pmap.get(key)
            if vals:
                blk.append(f"- **{lbl}:** {'; '.join(vals)}")
        sections.append("\n".join(blk))

    extra_meta: dict[str, object] = {"entry_count": len(items)}
    return "\n\n".join(sections), [], f"ics-native (entries={len(items)})", extra_meta


def convert_vcf(src: Path) -> tuple[str, list[str], str, dict[str, object]]:
    lines = _unfold_rfc_lines(read_text_with_fallback(src))
    cards: list[list[tuple[str, str]]] = []
    cur: list[tuple[str, str]] | None = None
    for ln in lines:
        up = ln.upper().strip()
        if up == "BEGIN:VCARD":
            cur = []
        elif up == "END:VCARD" and cur is not None:
            cards.append(cur)
            cur = None
        elif cur is not None and ":" in ln:
            k_raw, val = ln.split(":", 1)
            k_parts = k_raw.split(";")
            key = k_parts[0].upper()
            params = ";".join(k_parts[1:]).upper()
            if "QUOTED-PRINTABLE" in params:
                try:
                    val = quopri.decodestring(val.encode("ascii", errors="ignore")).decode("utf-8", errors="replace")
                except Exception:
                    pass
            cur.append((key, val.replace("\\n", " ").replace("\\;", ";").strip()))

    sections = [f"# {src.stem}"]
    for idx, props in enumerate(cards, start=1):
        pmap: dict[str, list[str]] = {}
        for k, v in props:
            if v:
                pmap.setdefault(k, []).append(v)
        name = (pmap.get("FN") or pmap.get("N") or [f"联系人 #{idx}"])[0]
        blk = [f"## {name}"]
        for lbl, key in (
            ("公司/组织", "ORG"),
            ("职位", "TITLE"),
            ("电话", "TEL"),
            ("邮箱", "EMAIL"),
            ("地址", "ADR"),
            ("网站", "URL"),
            ("备注", "NOTE"),
        ):
            vals = pmap.get(key)
            if vals:
                blk.append(f"- **{lbl}:** {'; '.join(vals)}")
        sections.append("\n".join(blk))

    extra_meta: dict[str, object] = {"contact_count": len(cards)}
    return "\n\n".join(sections), [], f"vcf-native (contacts={len(cards)})", extra_meta


# ---------------------------------------------------------------------------
# Feeds & Outlines (.opml, .rss, .atom)
# ---------------------------------------------------------------------------

def convert_feed_or_opml(src: Path) -> tuple[str, list[str], str, dict[str, object]]:
    raw = read_text_with_fallback(src)
    root = ET.fromstring(raw)
    tag_low = root.tag.rsplit("}", 1)[-1].lower()
    ext = src.suffix.lower()

    if ext == ".opml" or tag_low == "opml":
        title_el = root.find("./head/title")
        doc_title = (title_el.text or src.stem).strip() if title_el is not None else src.stem
        lines = [f"# {doc_title}", ""]

        def walk_outline(node: ET.Element, depth: int) -> None:
            for o in node.findall("outline"):
                txt = (o.attrib.get("text") or o.attrib.get("title") or "").strip()
                url = (o.attrib.get("xmlUrl") or o.attrib.get("htmlUrl") or "").strip()
                indent = "  " * depth
                label = f"[{txt}]({url})" if (url and txt) else (txt or url)
                if label:
                    lines.append(f"{indent}- {label}")
                walk_outline(o, depth + 1)

        body_el = root.find("body")
        if body_el is not None:
            walk_outline(body_el, 0)
        return "\n".join(lines).rstrip(), [], "opml-native", {"doc_title": doc_title}

    # RSS / Atom
    ns = root.tag.split("}")[0] + "}" if root.tag.startswith("{") else ""
    sections: list[str] = []
    if tag_low == "feed":
        t_el = root.find(f"{ns}title")
        doc_title = (t_el.text or src.stem).strip() if t_el is not None else src.stem
        sections.append(f"# {doc_title}")
        for entry in root.findall(f"{ns}entry"):
            et_el = entry.find(f"{ns}title")
            etitle = (et_el.text or "未命名条目").strip() if et_el is not None else "未命名条目"
            link_el = entry.find(f"{ns}link")
            link = link_el.attrib.get("href", "") if link_el is not None else ""
            updated_el = entry.find(f"{ns}updated") or entry.find(f"{ns}published")
            dt = (updated_el.text or "").strip() if updated_el is not None else ""
            content_el = entry.find(f"{ns}content") or entry.find(f"{ns}summary")
            body = (content_el.text or "").strip() if content_el is not None else ""
            blk = [f"## [{etitle}]({link})" if link else f"## {etitle}"]
            if dt:
                blk.append(f"_时间：{dt}_")
            if body:
                blk.append(body)
            sections.append("\n\n".join(blk))
        return "\n\n".join(sections), [], "atom-native", {"doc_title": doc_title}

    # RSS 2.0
    channel = root.find("channel") or root
    ct_el = channel.find("title")
    doc_title = (ct_el.text or src.stem).strip() if ct_el is not None else src.stem
    sections.append(f"# {doc_title}")
    for item in channel.findall("item"):
        it_el = item.find("title")
        ititle = (it_el.text or "未命名条目").strip() if it_el is not None else "未命名条目"
        ilink = (item.findtext("link") or "").strip()
        pub = (item.findtext("pubDate") or "").strip()
        desc = (item.findtext("description") or "").strip()
        blk = [f"## [{ititle}]({ilink})" if ilink else f"## {ititle}"]
        if pub:
            blk.append(f"_时间：{pub}_")
        if desc:
            blk.append(desc)
        sections.append("\n\n".join(blk))
    return "\n\n".join(sections), [], "rss-native", {"doc_title": doc_title}


# ---------------------------------------------------------------------------
# Subtitles (.srt, .vtt, .ass, .ssa, .lrc)
# ---------------------------------------------------------------------------

def convert_subtitle(src: Path) -> tuple[str, list[str], str, dict[str, object]]:
    content = read_text_with_fallback(src).strip()
    ext = src.suffix.lower()
    lines: list[str] = [f"# {src.name}", ""]
    if ext in {".srt", ".vtt"}:
        blocks = re.split(r"\r?\n\r?\n+", content)
        for blk in blocks:
            blines = [b.strip() for b in blk.splitlines() if b.strip()]
            if not blines or blines[0].upper().startswith("WEBVTT"):
                continue
            ts_idx = next((i for i, b in enumerate(blines) if "-->" in b), -1)
            if ts_idx >= 0:
                ts = blines[ts_idx]
                txt = " ".join(blines[ts_idx + 1 :]).strip()
                if txt:
                    lines.append(f"- `{ts}` {txt}")
            else:
                lines.append(" ".join(blines))
    elif ext in {".ass", ".ssa"}:
        for raw_ln in content.splitlines():
            if raw_ln.startswith("Dialogue:"):
                parts = raw_ln.split(",", 9)
                if len(parts) == 10:
                    start, end, txt = parts[1].strip(), parts[2].strip(), parts[9].strip()
                    txt_clean = re.sub(r"\{[^}]*\}", "", txt).replace("\\N", " ").strip()
                    if txt_clean:
                        lines.append(f"- `{start} --> {end}` {txt_clean}")
    else:  # .lrc
        for raw_ln in content.splitlines():
            m = re.match(r"^(\[[^\]]+\])(.*)$", raw_ln.strip())
            if m:
                lines.append(f"- `{m.group(1)}` {m.group(2).strip()}")
            elif raw_ln.strip():
                lines.append(raw_ln.strip())
    return "\n".join(lines).rstrip(), [], f"subtitle-native ({ext})", {}


# ---------------------------------------------------------------------------
# Images (Pillow dimensions + EXIF + optional OCR / VLM)
# ---------------------------------------------------------------------------

def convert_image(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
    options: ConvertOptions,
) -> tuple[str, list[str], str, dict[str, object]]:
    blob = src.read_bytes()
    rel_link = save_asset(blob, asset_subdir.parent, src.name, dst, dst_root)
    lines = [f"# {src.name}", "", f"![{src.name}]({rel_link})", ""]
    flags: list[str] = ["image_asset"]
    extra_meta: dict[str, object] = {}

    # Extract dimensions & EXIF metadata via Pillow
    try:
        from PIL import ExifTags, Image  # type: ignore

        with Image.open(src) as im:
            extra_meta["image_width"] = im.width
            extra_meta["image_height"] = im.height
            extra_meta["image_format"] = im.format or src.suffix.lstrip(".").upper()
            extra_meta["image_mode"] = im.mode
            exif = im.getexif()
            if exif:
                exif_items: list[str] = []
                for tag_id, val in exif.items():
                    tname = ExifTags.TAGS.get(tag_id, str(tag_id))
                    if tname in {"Make", "Model", "DateTime", "DateTimeOriginal", "Artist", "ImageDescription", "Software"}:
                        sval = str(val).strip()
                        if sval:
                            exif_items.append(f"- **{tname}:** {sval}")
                if exif_items:
                    lines.extend(["## 图片元数据 (EXIF)", "", *exif_items, ""])
    except Exception:
        pass

    note_parts = ["image-asset"]
    if options.enable_ocr:
        ocr_text, diag = try_ocr_image(src)
        if ocr_text:
            lines.extend(["## Extracted Text (OCR)", "", ocr_text, ""])
            note_parts.append(f"OCR({diag})")
        else:
            note_parts.append(f"OCR({diag})")
            flags.append("ocr_no_text")

    vlm_url, vlm_model, _ = options.effective_vlm()
    if vlm_url and vlm_model:
        vlm_text, vlm_diag = try_vlm_describe(src, options)
        if vlm_text:
            lines.extend(["## VLM 转录内容", "", vlm_text, ""])
            note_parts.append(f"VLM({vlm_diag})")
        else:
            note_parts.append(f"VLM({vlm_diag})")

    return "\n".join(lines), flags, "; ".join(note_parts), extra_meta


# ---------------------------------------------------------------------------
# Audio (optional --transcribe)
# ---------------------------------------------------------------------------

def convert_audio(
    src: Path,
    md_engine: object | None,
    options: ConvertOptions,
) -> tuple[str | None, list[str], str, dict[str, object]]:
    if not options.transcribe:
        return None, [], "audio skipped (use --transcribe to enable)", {}
    if md_engine is not None:
        res = md_engine.convert(str(src))  # type: ignore[attr-defined]
        txt = (getattr(res, "text_content", None) or str(res)).strip()
        if txt:
            return f"# {src.name}\n\n{txt}", ["audio_transcribed"], "markitdown-audio", {}
    raise RuntimeError("Audio transcription unavailable or returned empty text")
