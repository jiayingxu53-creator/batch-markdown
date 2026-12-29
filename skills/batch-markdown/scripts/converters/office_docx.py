"""High-fidelity native OOXML Word converter (.docx/.docm/.dotx/.dotm).

Preserves:
- Track Changes (<ins> / ~~del~~), comments ([^cN]), footnotes/endnotes
- Headers & footers
- Merged tables (HTML <table>) & nested tables
- OMML math formulas (m:oMath / m:oMathPara) -> LaTeX ($...$ / $$...$$)
- Ordered vs. unordered lists (word/numbering.xml)
- Textboxes (w:txbxContent) with mc:AlternateContent deduplication
- Embedded media (word/media/*), embedded charts (word/charts/*.xml), OLE embeddings
- External & internal anchor hyperlinks
- Document core metadata (docProps/core.xml)
"""

from __future__ import annotations

from pathlib import Path
import re
import xml.etree.ElementTree as ET
import zipfile

from .common import (
    A_NS,
    C_NS,
    MC_NS,
    M_NS,
    R_NS,
    V_NS,
    W_NS,
    parse_ooxml_chart_xml,
    parse_ooxml_core_props,
    parse_rels_xml,
    render_gfm_table,
    render_html_table,
    resolve_zip_target,
    save_asset,
)


def _docx_bool_prop(rpr: ET.Element | None, tag: str) -> bool:
    if rpr is None:
        return False
    el = rpr.find(f"{W_NS}{tag}")
    if el is None:
        return False
    val = el.attrib.get(f"{W_NS}val")
    if val is None:
        return True
    return val.lower() not in {"0", "false", "off", "none"}


# ---------------------------------------------------------------------------
# OMML -> LaTeX converter
# ---------------------------------------------------------------------------

_NARY_MAP = {
    "∑": r"\sum",
    "∏": r"\prod",
    "∐": r"\coprod",
    "∫": r"\int",
    "∬": r"\iint",
    "∭": r"\iiint",
    "∮": r"\oint",
    "⋃": r"\bigcup",
    "⋂": r"\bigcap",
    "⋁": r"\bigvee",
    "⋀": r"\bigwedge",
}

_ACC_MAP = {
    "^": r"\hat",
    "ˆ": r"\hat",
    "̂": r"\hat",
    "˜": r"\tilde",
    "̃": r"\tilde",
    "~": r"\tilde",
    "¯": r"\bar",
    "̄": r"\bar",
    "⃗": r"\vec",
    "˙": r"\dot",
    "̈": r"\ddot",
    "˘": r"\breve",
    "ˇ": r"\check",
}

_ORDERED_NUM_FMTS = {
    "decimal",
    "decimalZero",
    "upperRoman",
    "lowerRoman",
    "upperLetter",
    "lowerLetter",
    "ordinal",
    "chineseCounting",
    "chineseCountingThousand",
    "chineseLegalSimplified",
    "ideographTraditional",
    "ideographDigital",
    "taiwaneseCounting",
    "japaneseCounting",
    "koreanCounting",
}


def _omml_child_text(el: ET.Element | None) -> str:
    if el is None:
        return ""
    return "".join(_omml_to_latex(ch) for ch in el).strip()


def _omml_to_latex(el: ET.Element) -> str:
    tag = el.tag
    if tag == f"{M_NS}oMathPara":
        return " ".join(
            _omml_to_latex(ch) for ch in el if ch.tag == f"{M_NS}oMath"
        ).strip()
    if tag == f"{M_NS}oMath":
        return "".join(_omml_to_latex(ch) for ch in el).strip()
    if tag == f"{M_NS}r":
        parts: list[str] = []
        for ch in el:
            if ch.tag == f"{M_NS}t" and ch.text:
                parts.append(ch.text)
            elif ch.tag == f"{W_NS}t" and ch.text:
                parts.append(ch.text)
        return "".join(parts)
    if tag == f"{M_NS}t":
        return el.text or ""
    if tag == f"{M_NS}f":
        num = _omml_child_text(el.find(f"{M_NS}num"))
        den = _omml_child_text(el.find(f"{M_NS}den"))
        return rf"\frac{{{num}}}{{{den}}}"
    if tag == f"{M_NS}sSup":
        e = _omml_child_text(el.find(f"{M_NS}e"))
        sup = _omml_child_text(el.find(f"{M_NS}sup"))
        return f"{{{e}}}^{{{sup}}}"
    if tag == f"{M_NS}sSub":
        e = _omml_child_text(el.find(f"{M_NS}e"))
        sub = _omml_child_text(el.find(f"{M_NS}sub"))
        return f"{{{e}}}_{{{sub}}}"
    if tag == f"{M_NS}sSubSup":
        e = _omml_child_text(el.find(f"{M_NS}e"))
        sub = _omml_child_text(el.find(f"{M_NS}sub"))
        sup = _omml_child_text(el.find(f"{M_NS}sup"))
        return f"{{{e}}}_{{{sub}}}^{{{sup}}}"
    if tag == f"{M_NS}sPre":
        sub = _omml_child_text(el.find(f"{M_NS}sub"))
        sup = _omml_child_text(el.find(f"{M_NS}sup"))
        e = _omml_child_text(el.find(f"{M_NS}e"))
        return f"{{}}_{{{sub}}}^{{{sup}}}{e}"
    if tag == f"{M_NS}rad":
        deg = _omml_child_text(el.find(f"{M_NS}deg"))
        e = _omml_child_text(el.find(f"{M_NS}e"))
        if deg:
            return rf"\sqrt[{deg}]{{{e}}}"
        return rf"\sqrt{{{e}}}"
    if tag == f"{M_NS}nary":
        pr = el.find(f"{M_NS}naryPr")
        chr_val = "∫"
        if pr is not None:
            chr_el = pr.find(f"{M_NS}chr")
            if chr_el is not None:
                chr_val = chr_el.attrib.get(f"{M_NS}val", "∫")
        op = _NARY_MAP.get(chr_val, chr_val)
        sub = _omml_child_text(el.find(f"{M_NS}sub"))
        sup = _omml_child_text(el.find(f"{M_NS}sup"))
        e = _omml_child_text(el.find(f"{M_NS}e"))
        res = op
        if sub:
            res += f"_{{{sub}}}"
        if sup:
            res += f"^{{{sup}}}"
        if e:
            res += f" {e}"
        return res
    if tag == f"{M_NS}d":
        pr = el.find(f"{M_NS}dPr")
        beg = "("
        end = ")"
        if pr is not None:
            bc = pr.find(f"{M_NS}begChr")
            ec = pr.find(f"{M_NS}endChr")
            if bc is not None:
                beg = bc.attrib.get(f"{M_NS}val", "(")
            if ec is not None:
                end = ec.attrib.get(f"{M_NS}val", ")")
        inner = ", ".join(_omml_child_text(e) for e in el.findall(f"{M_NS}e"))
        l_delim = r"\{" if beg == "{" else (beg or ".")
        r_delim = r"\}" if end == "}" else (end or ".")
        return rf"\left{l_delim}{inner}\right{r_delim}"
    if tag == f"{M_NS}m":
        rows = []
        for mr in el.findall(f"{M_NS}mr"):
            cells = [_omml_child_text(e) for e in mr.findall(f"{M_NS}e")]
            rows.append(" & ".join(cells))
        return rf"\begin{{matrix}} {' \\\\ '.join(rows)} \end{{matrix}}"
    if tag == f"{M_NS}acc":
        pr = el.find(f"{M_NS}accPr")
        chr_val = "^"
        if pr is not None:
            c_el = pr.find(f"{M_NS}chr")
            if c_el is not None:
                chr_val = c_el.attrib.get(f"{M_NS}val", "^")
        cmd = _ACC_MAP.get(chr_val, r"\hat")
        e = _omml_child_text(el.find(f"{M_NS}e"))
        return rf"{cmd}{{{e}}}"
    if tag == f"{M_NS}bar":
        e = _omml_child_text(el.find(f"{M_NS}e"))
        pr = el.find(f"{M_NS}barPr")
        pos = "top"
        if pr is not None:
            p_el = pr.find(f"{M_NS}pos")
            if p_el is not None:
                pos = p_el.attrib.get(f"{M_NS}val", "top")
        cmd = r"\underline" if pos == "bot" else r"\overline"
        return rf"{cmd}{{{e}}}"
    if tag == f"{M_NS}limLow":
        e = _omml_child_text(el.find(f"{M_NS}e"))
        lim = _omml_child_text(el.find(f"{M_NS}lim"))
        return rf"\underset{{{lim}}}{{{e}}}"
    if tag == f"{M_NS}limUpp":
        e = _omml_child_text(el.find(f"{M_NS}e"))
        lim = _omml_child_text(el.find(f"{M_NS}lim"))
        return rf"\overset{{{lim}}}{{{e}}}"
    if tag == f"{M_NS}func":
        fname = _omml_child_text(el.find(f"{M_NS}fName"))
        e = _omml_child_text(el.find(f"{M_NS}e"))
        return rf"\operatorname{{{fname}}}{{{e}}}" if fname else e
    if tag == f"{M_NS}eqArr":
        lines = [_omml_child_text(e) for e in el.findall(f"{M_NS}e")]
        return r" \\ ".join(lines)
    if tag in {
        f"{M_NS}rPr",
        f"{M_NS}fPr",
        f"{M_NS}sSupPr",
        f"{M_NS}sSubPr",
        f"{M_NS}sSubSupPr",
        f"{M_NS}sPrePr",
        f"{M_NS}radPr",
        f"{M_NS}naryPr",
        f"{M_NS}dPr",
        f"{M_NS}mPr",
        f"{M_NS}accPr",
        f"{M_NS}barPr",
        f"{M_NS}limLowPr",
        f"{M_NS}limUppPr",
        f"{M_NS}funcPr",
        f"{M_NS}eqArrPr",
        f"{M_NS}ctrlPr",
        f"{W_NS}rPr",
    }:
        return ""
    return "".join(_omml_to_latex(ch) for ch in el)


# ---------------------------------------------------------------------------
# Numbering XML parser (ordered vs. unordered lists)
# ---------------------------------------------------------------------------

def _parse_numbering_map(zf: zipfile.ZipFile) -> dict[tuple[str, int], str]:
    """Return {(numId, ilvl): numFmt} from word/numbering.xml."""
    out: dict[tuple[str, int], str] = {}
    if "word/numbering.xml" not in zf.namelist():
        return out
    try:
        root = ET.fromstring(zf.read("word/numbering.xml"))
    except Exception:
        return out
    abstract_fmts: dict[tuple[str, int], str] = {}
    for abs_el in root.findall(f"{W_NS}abstractNum"):
        aid = abs_el.attrib.get(f"{W_NS}abstractNumId", "")
        for lvl_el in abs_el.findall(f"{W_NS}lvl"):
            try:
                ilvl = int(lvl_el.attrib.get(f"{W_NS}ilvl", "0"))
            except ValueError:
                ilvl = 0
            nf_el = lvl_el.find(f"{W_NS}numFmt")
            nf = nf_el.attrib.get(f"{W_NS}val", "bullet") if nf_el is not None else "bullet"
            abstract_fmts[(aid, ilvl)] = nf
    for num_el in root.findall(f"{W_NS}num"):
        nid = num_el.attrib.get(f"{W_NS}numId", "")
        aid_el = num_el.find(f"{W_NS}abstractNumId")
        if aid_el is None:
            continue
        aid = aid_el.attrib.get(f"{W_NS}val", "")
        for (a_id, ilvl), nf in abstract_fmts.items():
            if a_id == aid:
                out[(nid, ilvl)] = nf
        # Level overrides
        for ovr in num_el.findall(f"{W_NS}lvlOverride"):
            try:
                ilvl = int(ovr.attrib.get(f"{W_NS}ilvl", "0"))
            except ValueError:
                ilvl = 0
            lvl = ovr.find(f"{W_NS}lvl")
            if lvl is not None:
                nf_el = lvl.find(f"{W_NS}numFmt")
                if nf_el is not None:
                    out[(nid, ilvl)] = nf_el.attrib.get(f"{W_NS}val", "bullet")
    return out


def _pick_alternate_content(ac_el: ET.Element) -> ET.Element | None:
    choice = ac_el.find(f"{MC_NS}Choice")
    if choice is not None:
        return choice
    fallback = ac_el.find(f"{MC_NS}Fallback")
    return fallback


# ---------------------------------------------------------------------------
# Main DOCX converter
# ---------------------------------------------------------------------------

def convert_docx_rich(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
) -> tuple[str, list[str], str, dict[str, object]]:
    """Native OOXML parser with full v3 lossless enhancements."""
    flags: list[str] = []
    ins_count = 0
    del_count = 0
    merged_table_count = 0
    math_count = 0
    textbox_count = 0
    chart_count = 0
    ole_count = 0
    extracted_media: dict[str, str] = {}
    emitted_media: set[str] = set()
    emitted_charts: set[str] = set()
    comment_map: dict[str, dict[str, str]] = {}
    footnote_map: dict[str, str] = {}
    endnote_map: dict[str, str] = {}
    seen_comment_refs: set[str] = set()
    seen_fn_refs: set[str] = set()
    seen_en_refs: set[str] = set()
    ol_counters: dict[tuple[str, int], int] = {}
    extra_meta: dict[str, object] = {}

    with zipfile.ZipFile(src, "r") as zf:
        names = set(zf.namelist())
        if "word/document.xml" not in names:
            raise ValueError("Missing word/document.xml")

        extra_meta = parse_ooxml_core_props(zf)
        num_fmt_map = _parse_numbering_map(zf)

        all_media_names = sorted(
            n for n in names if n.startswith("word/media/") and not n.endswith("/")
        )
        all_chart_names = sorted(
            n for n in names if re.match(r"^word/charts/chart\d*\.xml$", n)
        )
        all_embedding_names = sorted(
            n for n in names if n.startswith("word/embeddings/") and not n.endswith("/")
        )

        def get_media_link(zip_path: str) -> str | None:
            if zip_path in extracted_media:
                emitted_media.add(zip_path)
                return extracted_media[zip_path]
            if zip_path not in names:
                return None
            data = zf.read(zip_path)
            link = save_asset(data, asset_subdir, Path(zip_path).name, dst, dst_root)
            extracted_media[zip_path] = link
            emitted_media.add(zip_path)
            return link

        # Comments
        if "word/comments.xml" in names:
            try:
                croot = ET.fromstring(zf.read("word/comments.xml"))
                for c_el in croot.findall(f".//{W_NS}comment"):
                    cid = c_el.attrib.get(f"{W_NS}id", "")
                    author = c_el.attrib.get(f"{W_NS}author", "")
                    date = c_el.attrib.get(f"{W_NS}date", "")
                    p_texts = []
                    for p in c_el.findall(f".//{W_NS}p"):
                        pt = "".join(t.text or "" for t in p.findall(f".//{W_NS}t")).strip()
                        if pt:
                            p_texts.append(pt)
                    texts = [t.text or "" for t in c_el.findall(f".//{W_NS}t")]
                    body_txt = " ".join(p_texts) if p_texts else "".join(texts).strip()
                    if cid:
                        comment_map[cid] = {"author": author, "date": date, "text": body_txt}
            except Exception:
                pass

        # Footnotes / Endnotes
        def load_notes(xml_name: str, tag: str) -> dict[str, str]:
            res: dict[str, str] = {}
            if xml_name not in names:
                return res
            try:
                nroot = ET.fromstring(zf.read(xml_name))
                for el in nroot.findall(f".//{W_NS}{tag}"):
                    ntype = el.attrib.get(f"{W_NS}type", "")
                    if ntype in {"separator", "continuationSeparator"}:
                        continue
                    nid = el.attrib.get(f"{W_NS}id", "")
                    txt = "".join(t.text or "" for t in el.findall(f".//{W_NS}t")).strip()
                    if nid and txt:
                        res[nid] = txt
            except Exception:
                pass
            return res

        footnote_map = load_notes("word/footnotes.xml", "footnote")
        endnote_map = load_notes("word/endnotes.xml", "endnote")

        def extract_drawing_assets(el: ET.Element, rels: dict[str, tuple[str, str]]) -> list[str]:
            nonlocal textbox_count, chart_count
            out_parts: list[str] = []
            # Walk respecting mc:AlternateContent so Choice/Fallback aren't duplicated
            stack = list(el)
            for child in stack:
                ctag = child.tag
                if ctag == f"{MC_NS}AlternateContent":
                    chosen = _pick_alternate_content(child)
                    if chosen is not None:
                        out_parts.extend(extract_drawing_assets(chosen, rels))
                    continue
                if ctag == f"{A_NS}blip":
                    rid = child.attrib.get(f"{R_NS}embed") or child.attrib.get(f"{R_NS}link")
                    if rid and rid in rels:
                        target, _ = rels[rid]
                        if not target.startswith(("http://", "https://")):
                            zpath = resolve_zip_target("word", target)
                            link = get_media_link(zpath)
                            if link:
                                out_parts.append(f"![{Path(zpath).name}]({link})")
                    continue
                if ctag == f"{V_NS}imagedata":
                    rid = child.attrib.get(f"{R_NS}id")
                    if rid and rid in rels:
                        target, _ = rels[rid]
                        if not target.startswith(("http://", "https://")):
                            zpath = resolve_zip_target("word", target)
                            link = get_media_link(zpath)
                            if link:
                                out_parts.append(f"![{Path(zpath).name}]({link})")
                    continue
                if ctag == f"{C_NS}chart":
                    rid = child.attrib.get(f"{R_NS}id")
                    if rid and rid in rels:
                        target, _ = rels[rid]
                        zpath = resolve_zip_target("word", target)
                        if zpath in names and zpath not in emitted_charts:
                            emitted_charts.add(zpath)
                            chart_md = parse_ooxml_chart_xml(zf.read(zpath))
                            if chart_md:
                                chart_count += 1
                                out_parts.append(f"\n\n{chart_md}\n\n")
                    continue
                if ctag == f"{W_NS}txbxContent":
                    tb_blocks: list[str] = []
                    for tb_ch in child:
                        if tb_ch.tag == f"{W_NS}p":
                            tp = render_paragraph(tb_ch, rels, in_textbox=True)
                            if tp:
                                tb_blocks.append(tp)
                        elif tb_ch.tag == f"{W_NS}tbl":
                            tt = render_table(tb_ch, rels)
                            if tt:
                                tb_blocks.append(tt)
                    if tb_blocks:
                        textbox_count += 1
                        quoted = "\n> ".join("\n\n".join(tb_blocks).splitlines())
                        out_parts.append(f"\n\n> [文本框] {quoted}\n\n")
                    continue
                out_parts.extend(extract_drawing_assets(child, rels))
            return out_parts

        def render_run(
            r_el: ET.Element,
            rels: dict[str, tuple[str, str]],
            mode: str = "normal",
        ) -> str:
            parts: list[str] = []
            rpr = r_el.find(f"{W_NS}rPr")
            for child in r_el:
                ctag = child.tag
                if ctag == f"{W_NS}t" or ctag == f"{W_NS}delText":
                    parts.append(child.text or "")
                elif ctag == f"{W_NS}tab":
                    parts.append("\t")
                elif ctag in {f"{W_NS}br", f"{W_NS}cr"}:
                    parts.append("\n")
                elif ctag == f"{W_NS}commentReference":
                    cid = child.attrib.get(f"{W_NS}id", "")
                    if cid and cid in comment_map:
                        seen_comment_refs.add(cid)
                        parts.append(f"[^c{cid}]")
                elif ctag == f"{W_NS}footnoteReference":
                    nid = child.attrib.get(f"{W_NS}id", "")
                    if nid and nid in footnote_map:
                        seen_fn_refs.add(nid)
                        parts.append(f"[^fn{nid}]")
                elif ctag == f"{W_NS}endnoteReference":
                    nid = child.attrib.get(f"{W_NS}id", "")
                    if nid and nid in endnote_map:
                        seen_en_refs.add(nid)
                        parts.append(f"[^en{nid}]")
                elif ctag in {f"{W_NS}drawing", f"{W_NS}pict", f"{W_NS}object"}:
                    parts.extend(extract_drawing_assets(child, rels))
                elif ctag == f"{MC_NS}AlternateContent":
                    chosen = _pick_alternate_content(child)
                    if chosen is not None:
                        parts.extend(extract_drawing_assets(chosen, rels))

            text = "".join(parts)
            if not text:
                return ""
            if mode == "normal" and text.strip():
                if not re.fullmatch(
                    r"(\[\^[^\]]+\]|!\[[^\]]*\]\([^)]+\))+", text.strip()
                ) and "> [文本框]" not in text and "### 图表" not in text:
                    is_bold = _docx_bool_prop(rpr, "b")
                    is_italic = _docx_bool_prop(rpr, "i")
                    is_strike = _docx_bool_prop(rpr, "strike")
                    lead = text[: len(text) - len(text.lstrip())]
                    trail = text[len(text.rstrip()) :]
                    core = text.strip()
                    if is_strike:
                        core = f"~~{core}~~"
                    if is_bold and is_italic:
                        core = f"***{core}***"
                    elif is_bold:
                        core = f"**{core}**"
                    elif is_italic:
                        core = f"*{core}*"
                    text = f"{lead}{core}{trail}"
            return text

        def render_inline_children(
            parent: ET.Element,
            rels: dict[str, tuple[str, str]],
            mode: str = "normal",
        ) -> str:
            nonlocal ins_count, del_count, math_count
            out: list[str] = []
            for child in parent:
                ctag = child.tag
                if ctag == f"{W_NS}r":
                    out.append(render_run(child, rels, mode=mode))
                elif ctag == f"{M_NS}oMathPara":
                    latex = _omml_to_latex(child)
                    if latex:
                        math_count += 1
                        out.append(f"\n\n$$\n{latex}\n$$\n\n")
                elif ctag == f"{M_NS}oMath":
                    latex = _omml_to_latex(child)
                    if latex:
                        math_count += 1
                        out.append(f"${latex}$")
                elif ctag == f"{W_NS}ins":
                    ins_count += 1
                    inner = render_inline_children(child, rels, mode="ins")
                    if inner:
                        out.append(f"<ins>{inner}</ins>")
                elif ctag == f"{W_NS}del":
                    del_count += 1
                    inner = render_inline_children(child, rels, mode="del")
                    if inner:
                        out.append(f"~~{inner}~~")
                elif ctag == f"{W_NS}hyperlink":
                    rid = child.attrib.get(f"{R_NS}id", "")
                    anchor = child.attrib.get(f"{W_NS}anchor", "")
                    inner = render_inline_children(child, rels, mode=mode)
                    url = rels.get(rid, ("", ""))[0] if rid else ""
                    if not url and anchor:
                        url = f"#{anchor}"
                    if url and inner.strip():
                        out.append(f"[{inner.strip()}]({url})")
                    else:
                        out.append(inner)
                elif ctag in {f"{W_NS}smartTag", f"{W_NS}fldSimple"}:
                    out.append(render_inline_children(child, rels, mode=mode))
                elif ctag == f"{W_NS}sdt":
                    sc = child.find(f"{W_NS}sdtContent")
                    if sc is not None:
                        out.append(render_inline_children(sc, rels, mode=mode))
                elif ctag == f"{MC_NS}AlternateContent":
                    chosen = _pick_alternate_content(child)
                    if chosen is not None:
                        out.append(render_inline_children(chosen, rels, mode=mode))
                elif ctag == f"{W_NS}commentReference":
                    cid = child.attrib.get(f"{W_NS}id", "")
                    if cid and cid in comment_map and cid not in seen_comment_refs:
                        seen_comment_refs.add(cid)
                        out.append(f"[^c{cid}]")
                elif ctag == f"{W_NS}p":
                    out.append(render_inline_children(child, rels, mode=mode))
            return "".join(out)

        def detect_heading_level(p_el: ET.Element) -> int | None:
            ppr = p_el.find(f"{W_NS}pPr")
            if ppr is None:
                return None
            pstyle = ppr.find(f"{W_NS}pStyle")
            if pstyle is not None:
                val = pstyle.attrib.get(f"{W_NS}val", "")
                m = re.match(r"^(?:heading|标题)\s*([1-6])$", val.strip(), re.I)
                if m:
                    return int(m.group(1))
                m2 = re.match(r"^Heading([1-6])$", val.strip(), re.I)
                if m2:
                    return int(m2.group(1))
                if val.strip().lower() in {"title", "标题"}:
                    return 1
            outline = ppr.find(f"{W_NS}outlineLvl")
            if outline is not None:
                try:
                    lvl = int(outline.attrib.get(f"{W_NS}val", "9"))
                    if 0 <= lvl <= 5:
                        return lvl + 1
                except ValueError:
                    pass
            return None

        def render_paragraph(
            p_el: ET.Element,
            rels: dict[str, tuple[str, str]],
            in_textbox: bool = False,
        ) -> str:
            text = render_inline_children(p_el, rels).strip()
            if not text:
                return ""
            h_lvl = detect_heading_level(p_el) if not in_textbox else None
            if h_lvl:
                return f"{'#' * h_lvl} {text}"
            ppr = p_el.find(f"{W_NS}pPr")
            if ppr is not None:
                numpr = ppr.find(f"{W_NS}numPr")
                if numpr is not None:
                    ilvl_el = numpr.find(f"{W_NS}ilvl")
                    numid_el = numpr.find(f"{W_NS}numId")
                    ilvl = 0
                    if ilvl_el is not None:
                        try:
                            ilvl = max(0, min(6, int(ilvl_el.attrib.get(f"{W_NS}val", "0"))))
                        except ValueError:
                            ilvl = 0
                    nid = numid_el.attrib.get(f"{W_NS}val", "") if numid_el is not None else ""
                    nfmt = num_fmt_map.get((nid, ilvl), "bullet")
                    indent = "  " * ilvl
                    if nid and nfmt in _ORDERED_NUM_FMTS:
                        key = (nid, ilvl)
                        ol_counters[key] = ol_counters.get(key, 0) + 1
                        # Reset deeper levels
                        for k in [kk for kk in ol_counters if kk[0] == nid and kk[1] > ilvl]:
                            del ol_counters[k]
                        return f"{indent}{ol_counters[key]}. {text}"
                    return f"{indent}- {text}"
            return text

        def render_table(tbl_el: ET.Element, rels: dict[str, tuple[str, str]]) -> str:
            nonlocal merged_table_count
            raw_rows = tbl_el.findall(f"{W_NS}tr")
            if not raw_rows:
                return ""
            has_merge = False
            matrix: list[list[dict]] = []
            vmerge_active: dict[int, dict] = {}

            for tr in raw_rows:
                col_idx = 0
                row_cells: list[dict] = []
                for tc in tr.findall(f"{W_NS}tc"):
                    tcpr = tc.find(f"{W_NS}tcPr")
                    colspan = 1
                    vmerge_state: str | None = None
                    if tcpr is not None:
                        gs = tcpr.find(f"{W_NS}gridSpan")
                        if gs is not None:
                            try:
                                colspan = max(1, int(gs.attrib.get(f"{W_NS}val", "1")))
                            except ValueError:
                                colspan = 1
                            if colspan > 1:
                                has_merge = True
                        vm = tcpr.find(f"{W_NS}vMerge")
                        if vm is not None:
                            vm_val = vm.attrib.get(f"{W_NS}val", "continue")
                            vmerge_state = "restart" if vm_val == "restart" else "continue"
                            has_merge = True

                    cell_parts: list[str] = []
                    for child in tc:
                        if child.tag == f"{W_NS}p":
                            pt = render_inline_children(child, rels).strip()
                            if pt:
                                cell_parts.append(pt)
                        elif child.tag == f"{W_NS}tbl":
                            nested_text = render_table(child, rels)
                            if nested_text:
                                cell_parts.append(re.sub(r"<[^>]+>", " ", nested_text).strip())
                    cell_text = "\n".join(cell_parts).strip()

                    if vmerge_state == "continue" and col_idx in vmerge_active:
                        root = vmerge_active[col_idx]
                        root["rowspan"] += 1
                        if cell_text:
                            root["text"] = (root["text"] + "\n" + cell_text).strip()
                    else:
                        entry = {"text": cell_text, "colspan": colspan, "rowspan": 1}
                        row_cells.append(entry)
                        if vmerge_state == "restart":
                            for c_off in range(colspan):
                                vmerge_active[col_idx + c_off] = entry
                        else:
                            for c_off in range(colspan):
                                vmerge_active.pop(col_idx + c_off, None)
                    col_idx += colspan
                matrix.append(row_cells)

            if has_merge:
                merged_table_count += 1
                return render_html_table(matrix, first_row_header=True)
            return render_gfm_table([[c["text"] for c in row] for row in matrix])

        def parse_part_blocks(xml_path: str, rels_path: str) -> list[str]:
            if xml_path not in names:
                return []
            part_rels = parse_rels_xml(zf, rels_path)
            part_root = ET.fromstring(zf.read(xml_path))
            out_blocks: list[str] = []
            for ch in part_root:
                if ch.tag == f"{W_NS}p":
                    b = render_paragraph(ch, part_rels)
                    if b:
                        out_blocks.append(b)
                elif ch.tag == f"{W_NS}tbl":
                    t = render_table(ch, part_rels)
                    if t:
                        out_blocks.append(t)
                elif ch.tag == f"{W_NS}sdt":
                    sc = ch.find(f"{W_NS}sdtContent")
                    if sc is not None:
                        for sub in sc:
                            if sub.tag == f"{W_NS}p":
                                b = render_paragraph(sub, part_rels)
                                if b:
                                    out_blocks.append(b)
            return out_blocks

        header_blocks: list[str] = []
        footer_blocks: list[str] = []
        for nm in sorted(names):
            if re.match(r"^word/header\d*\.xml$", nm):
                for b in parse_part_blocks(nm, f"word/_rels/{Path(nm).name}.rels"):
                    if b not in header_blocks:
                        header_blocks.append(b)
            elif re.match(r"^word/footer\d*\.xml$", nm):
                for b in parse_part_blocks(nm, f"word/_rels/{Path(nm).name}.rels"):
                    if b not in footer_blocks:
                        footer_blocks.append(b)

        doc_rels = parse_rels_xml(zf, "word/_rels/document.xml.rels")
        doc_root = ET.fromstring(zf.read("word/document.xml"))
        body_el = doc_root.find(f"{W_NS}body")
        body_blocks: list[str] = []

        def walk_body(container: ET.Element) -> None:
            for child in container:
                if child.tag == f"{W_NS}p":
                    txt = render_paragraph(child, doc_rels)
                    if txt:
                        body_blocks.append(txt)
                elif child.tag == f"{W_NS}tbl":
                    tbl_md = render_table(child, doc_rels)
                    if tbl_md:
                        body_blocks.append(tbl_md)
                elif child.tag == f"{W_NS}sdt":
                    sc = child.find(f"{W_NS}sdtContent")
                    if sc is not None:
                        walk_body(sc)
                elif child.tag == f"{MC_NS}AlternateContent":
                    chosen = _pick_alternate_content(child)
                    if chosen is not None:
                        walk_body(chosen)

        if body_el is not None:
            walk_body(body_el)

        orphan_media_links: list[str] = []
        for mp in all_media_names:
            if mp not in emitted_media:
                link = get_media_link(mp)
                if link:
                    orphan_media_links.append(f"- ![{Path(mp).name}]({link})")

        orphan_chart_mds: list[str] = []
        for cp in all_chart_names:
            if cp not in emitted_charts:
                cmd = parse_ooxml_chart_xml(zf.read(cp))
                if cmd:
                    chart_count += 1
                    orphan_chart_mds.append(cmd)

        ole_links: list[str] = []
        for ep in all_embedding_names:
            data = zf.read(ep)
            fname = Path(ep).name
            link = save_asset(data, asset_subdir, fname, dst, dst_root)
            ole_count += 1
            ole_links.append(f"- [{fname}]({link}) ({len(data):,} bytes)")

    sections: list[str] = []
    if header_blocks:
        sections.append("> **页眉**：" + " / ".join(b.replace("\n", " ") for b in header_blocks))
    if body_blocks:
        sections.extend(body_blocks)
    if orphan_chart_mds:
        sections.append("## 内嵌图表 (Charts)")
        sections.extend(orphan_chart_mds)
    if footer_blocks:
        sections.append("> **页脚**：" + " / ".join(b.replace("\n", " ") for b in footer_blocks))
    if orphan_media_links:
        sections.append("## 内嵌媒体资产 (Embedded Media)")
        sections.append("\n".join(orphan_media_links))
    if ole_links:
        sections.append("## 内嵌对象/附件 (OLE Embeddings)")
        sections.append("\n".join(ole_links))
    if comment_map:
        c_lines = ["## 文档批注 (Comments)"]
        for cid, info in comment_map.items():
            meta_parts = [p for p in (info["author"], info["date"][:10] if info["date"] else "") if p]
            meta = f"（{' · '.join(meta_parts)}）" if meta_parts else ""
            c_lines.append(f"- [^c{cid}]{meta}: {info['text']}")
        sections.append("\n".join(c_lines))
    if footnote_map or endnote_map:
        fn_lines = ["## 脚注与尾注 (Footnotes / Endnotes)"]
        for nid, txt in footnote_map.items():
            fn_lines.append(f"- [^fn{nid}]: {txt}")
        for nid, txt in endnote_map.items():
            fn_lines.append(f"- [^en{nid}]: {txt}")
        sections.append("\n".join(fn_lines))

    if ins_count or del_count:
        flags.append(f"track_changes(ins={ins_count},del={del_count})")
    if comment_map:
        flags.append(f"comments({len(comment_map)})")
    if footnote_map or endnote_map:
        flags.append(f"footnotes({len(footnote_map) + len(endnote_map)})")
    if math_count:
        flags.append(f"math_formulas({math_count})")
    if textbox_count:
        flags.append(f"textboxes({textbox_count})")
    if chart_count:
        flags.append(f"charts({chart_count})")
    if ole_count:
        flags.append(f"embedded_ole({ole_count})")
    if extracted_media:
        flags.append(f"embedded_media({len(extracted_media)})")
    if merged_table_count:
        flags.append(f"merged_tables({merged_table_count})")

    md_text = re.sub(r"\n{3,}", "\n\n", "\n\n".join(sections)).strip()
    note_parts = ["docx-native"]
    if flags:
        note_parts.append(", ".join(flags))
    return md_text, flags, "; ".join(note_parts), extra_meta
