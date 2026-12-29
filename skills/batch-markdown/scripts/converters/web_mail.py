"""High-fidelity web & email converters (.html/.htm/.xhtml/.mhtml/.mht/.eml/.msg)."""

from __future__ import annotations

import base64
from email import policy
from email.parser import BytesParser
from pathlib import Path
import re
import urllib.parse

from .common import (
    ConvertOptions,
    DATA_URI_RE,
    _ext_from_mime,
    read_text_with_fallback,
    sanitize_filename,
    save_asset,
)


def convert_html_string(
    raw_html: str,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
    options: ConvertOptions,
    cid_map: dict[str, str] | None = None,
    location_map: dict[str, str] | None = None,
    base_dir: Path | None = None,
    include_title: bool = True,
) -> tuple[str, list[str], dict[str, object]]:
    """Convert HTML preserving merged tables, SVG assets & text, data-URI/local images, media links & meta."""
    from bs4 import BeautifulSoup  # type: ignore
    from markdownify import markdownify as md_convert  # type: ignore

    flags: list[str] = []
    extra_meta: dict[str, object] = {}
    soup = BeautifulSoup(raw_html, "lxml")

    # Extract meta tags before cleanup
    for mtag in soup.find_all("meta"):
        mname = (mtag.get("name") or mtag.get("property") or "").lower().strip()
        mcontent = (mtag.get("content") or "").strip()
        if not mcontent:
            continue
        if mname in {"author", "article:author"} and "doc_author" not in extra_meta:
            extra_meta["doc_author"] = mcontent
        elif mname in {"description", "og:description"} and "doc_description" not in extra_meta:
            extra_meta["doc_description"] = mcontent
        elif mname == "keywords" and "doc_keywords" not in extra_meta:
            extra_meta["doc_keywords"] = mcontent

    for tag_name in ("script", "style", "noscript"):
        for t in soup.find_all(tag_name):
            t.decompose()

    if options.strip_nav:
        nav_count = 0
        for nav in soup.find_all("nav"):
            nav_count += 1
            nav.decompose()
        if nav_count:
            flags.append(f"stripped_nav({nav_count})")

    # Extract data-URI images, rewrite CID/Content-Location links, copy local relative images
    extracted_img = 0
    for img in soup.find_all("img"):
        src_attr = (img.get("src") or "").strip()
        if not src_attr:
            continue
        if cid_map and src_attr.lower().startswith("cid:"):
            cid_key = src_attr[4:].strip().strip("<>")
            if cid_key in cid_map:
                img["src"] = cid_map[cid_key]
            continue
        if location_map and src_attr in location_map:
            img["src"] = location_map[src_attr]
            continue
        m = DATA_URI_RE.match(src_attr)
        if m and ";base64," in src_attr[:80].lower():
            mime = m.group(1) or "image/png"
            b64_payload = re.sub(r"\s+", "", m.group(2))
            try:
                blob = base64.b64decode(b64_payload)
                extracted_img += 1
                fname = f"inline_img_{extracted_img}{_ext_from_mime(mime)}"
                img["src"] = save_asset(blob, asset_subdir, fname, dst, dst_root)
            except Exception:
                pass
            continue
        if base_dir is not None and not src_attr.startswith(("http://", "https://", "data:", "cid:", "#")):
            unquoted = urllib.parse.unquote(src_attr.split("?", 1)[0].split("#", 1)[0])
            cand = (base_dir / unquoted).resolve()
            if cand.is_file():
                try:
                    extracted_img += 1
                    img["src"] = save_asset(cand.read_bytes(), asset_subdir, cand.name, dst, dst_root)
                except OSError:
                    pass
    if extracted_img:
        flags.append(f"embedded_media({extracted_img})")

    # Preserve video/audio/iframe src links instead of silently losing them
    media_links_count = 0
    for tag_name in ("video", "audio", "iframe"):
        for el in soup.find_all(tag_name):
            src_url = (el.get("src") or "").strip()
            if not src_url:
                source_el = el.find("source")
                if source_el:
                    src_url = (source_el.get("src") or "").strip()
            if src_url:
                media_links_count += 1
                label = el.get("title") or el.get_text(" ", strip=True) or f"嵌入 {tag_name}"
                a_tag = soup.new_tag("a", href=src_url)
                a_tag.string = f"[{tag_name.upper()}] {label}"
                p_tag = soup.new_tag("p")
                p_tag.append(a_tag)
                el.replace_with(p_tag)
    if media_links_count:
        flags.append(f"media_links({media_links_count})")

    # Preserve inline SVG both as extracted .svg asset (when non-trivial) AND text annotations
    svg_texts_count = 0
    svg_saved_count = 0
    for svg in soup.find_all("svg"):
        labels = [
            " ".join(t.get_text(" ", strip=True).split())
            for t in svg.find_all(["text", "title"])
        ]
        labels = [lb for lb in labels if lb]
        svg_raw = str(svg)
        rep_nodes = []
        if len(svg_raw) >= 120:
            svg_saved_count += 1
            fname = f"inline_svg_{svg_saved_count}.svg"
            try:
                link = save_asset(svg_raw.encode("utf-8"), asset_subdir, fname, dst, dst_root)
                img_rep = soup.new_tag("img", src=link, alt=f"SVG {svg_saved_count}")
                rep_nodes.append(img_rep)
            except Exception:
                pass
        if labels:
            svg_texts_count += 1
            bq = soup.new_tag("blockquote")
            bq.string = "[SVG 图形标注] " + " | ".join(labels)
            rep_nodes.append(bq)
        if rep_nodes:
            parent_p = soup.new_tag("div")
            for node in rep_nodes:
                parent_p.append(node)
            svg.replace_with(parent_p)
        else:
            svg.decompose()
    if svg_texts_count:
        flags.append(f"svg_annotations({svg_texts_count})")
    if svg_saved_count:
        flags.append(f"svg_assets({svg_saved_count})")

    # Protect tables containing colspan / rowspan from lossy GFM flattening
    placeholders: dict[str, str] = {}
    merged_tbl_count = 0
    for tbl in soup.find_all("table"):
        has_span = any(
            (cell.has_attr("colspan") and str(cell["colspan"]).isdigit() and int(cell["colspan"]) > 1)
            or (cell.has_attr("rowspan") and str(cell["rowspan"]).isdigit() and int(cell["rowspan"]) > 1)
            for cell in tbl.find_all(["td", "th"])
        )
        if has_span:
            merged_tbl_count += 1
            token = f"ZZHTMLTABLETOKEN{merged_tbl_count}ZZ"
            for tag in tbl.find_all(True):
                allowed = {}
                if tag.name in {"td", "th"}:
                    for attr in ("colspan", "rowspan"):
                        if tag.has_attr(attr):
                            allowed[attr] = tag[attr]
                tag.attrs = allowed
            tbl.attrs = {}
            placeholders[token] = str(tbl)
            p_rep = soup.new_tag("p")
            p_rep.string = token
            tbl.replace_with(p_rep)
    if merged_tbl_count:
        flags.append(f"merged_tables({merged_tbl_count})")

    target = soup.body if soup.body is not None else soup
    title_text = soup.title.get_text(strip=True) if soup.title else ""
    if title_text and "doc_title" not in extra_meta:
        extra_meta["doc_title"] = title_text

    md_body = md_convert(str(target), heading_style="ATX", bullets="-")
    md_body = re.sub(r"\n{3,}", "\n\n", md_body).strip()

    for token, html_tbl in placeholders.items():
        md_body = md_body.replace(token, f"\n\n{html_tbl}\n\n")
    md_body = re.sub(r"\n{3,}", "\n\n", md_body).strip()

    if include_title and title_text and not md_body.startswith(f"# {title_text}"):
        md_body = f"# {title_text}\n\n{md_body}" if md_body else f"# {title_text}"
    return md_body, flags, extra_meta


def convert_html_rich(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
    options: ConvertOptions,
) -> tuple[str, list[str], str, dict[str, object]]:
    raw_html = read_text_with_fallback(src)
    md_body, flags, extra_meta = convert_html_string(
        raw_html,
        dst=dst,
        dst_root=dst_root,
        asset_subdir=asset_subdir,
        options=options,
        base_dir=src.parent,
    )
    note = "html-native" + (f"; {', '.join(flags)}" if flags else "")
    return md_body, flags, note, extra_meta


def convert_mhtml_rich(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
    options: ConvertOptions,
) -> tuple[str, list[str], str, dict[str, object]]:
    """Native MHTML/MHT MIME parser preserving embedded images via Content-ID & Content-Location."""
    msg = BytesParser(policy=policy.default).parsebytes(src.read_bytes())
    flags: list[str] = []
    extra_meta: dict[str, object] = {}
    cid_map: dict[str, str] = {}
    loc_map: dict[str, str] = {}
    html_body = ""
    img_count = 0

    subj = str(msg.get("Subject") or "").strip()
    if subj:
        extra_meta["doc_title"] = subj
    loc = str(msg.get("Snapshot-Content-Location") or "").strip()
    if loc:
        extra_meta["snapshot_url"] = loc

    for part in msg.walk():
        if part.is_multipart():
            continue
        ctype = (part.get_content_type() or "").lower()
        cid_raw = (part.get("Content-ID") or "").strip().strip("<>")
        cloc = (part.get("Content-Location") or "").strip()

        if ctype == "text/html" and not html_body:
            try:
                html_body = part.get_content()
            except Exception:
                raw = part.get_payload(decode=True) or b""
                html_body = raw.decode("utf-8", errors="replace")
        elif ctype.startswith("image/"):
            payload = part.get_payload(decode=True) or b""
            if not payload:
                continue
            img_count += 1
            base_name = Path(urllib.parse.urlparse(cloc).path).name if cloc else ""
            if not base_name:
                base_name = f"mhtml_img_{img_count}{_ext_from_mime(ctype)}"
            link = save_asset(payload, asset_subdir, base_name, dst, dst_root)
            if cid_raw:
                cid_map[cid_raw] = link
            if cloc:
                loc_map[cloc] = link

    if not html_body:
        raise ValueError("No text/html part found in MHTML archive")

    body_md, html_flags, h_meta = convert_html_string(
        html_body,
        dst=dst,
        dst_root=dst_root,
        asset_subdir=asset_subdir,
        options=options,
        cid_map=cid_map,
        location_map=loc_map,
    )
    extra_meta.update({k: v for k, v in h_meta.items() if k not in extra_meta})
    flags.extend(html_flags)
    if img_count:
        flags.append(f"embedded_media({img_count})")
    note = "mhtml-native" + (f"; {', '.join(flags)}" if flags else "")
    return body_md, flags, note, extra_meta


def convert_eml(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
    options: ConvertOptions,
) -> tuple[str, list[str], str, dict[str, object]]:
    """Native .eml parser decoding RFC 2047 headers, Cc/Bcc, HTML/plain body, CID images & attachments."""
    msg = BytesParser(policy=policy.default).parsebytes(src.read_bytes())
    flags: list[str] = []
    extra_meta: dict[str, object] = {}

    def hdr(name: str) -> str:
        val = msg.get(name)
        return str(val).strip() if val is not None else ""

    subject = hdr("Subject") or src.name
    extra_meta["doc_title"] = subject
    header_lines = [f"# {subject}", ""]
    for label, field_name in (
        ("From", "From"),
        ("To", "To"),
        ("Cc", "Cc"),
        ("Bcc", "Bcc"),
        ("Reply-To", "Reply-To"),
        ("Date", "Date"),
        ("Message-ID", "Message-ID"),
    ):
        v = hdr(field_name)
        if v:
            header_lines.append(f"- **{label}:** {v}")

    cid_map: dict[str, str] = {}
    attachments: list[tuple[str, int, str]] = []
    plain_parts: list[str] = []
    html_parts: list[str] = []

    for part in msg.walk():
        if part.is_multipart():
            continue
        disp = (part.get_content_disposition() or "").lower()
        ctype = (part.get_content_type() or "").lower()
        filename = part.get_filename()
        cid_raw = (part.get("Content-ID") or "").strip().strip("<>")

        if cid_raw:
            payload = part.get_payload(decode=True) or b""
            safe_fn = sanitize_filename(filename or f"inline_{len(cid_map)+1}{_ext_from_mime(ctype)}")
            link = save_asset(payload, asset_subdir, safe_fn, dst, dst_root)
            cid_map[cid_raw] = link
        elif disp == "attachment" or (filename and disp != "inline"):
            payload = part.get_payload(decode=True) or b""
            safe_fn = sanitize_filename(filename or f"attachment_{len(attachments)+1}{_ext_from_mime(ctype)}")
            link = save_asset(payload, asset_subdir, safe_fn, dst, dst_root)
            attachments.append((safe_fn, len(payload), link))
        elif filename and ctype.startswith("image/"):
            payload = part.get_payload(decode=True) or b""
            safe_fn = sanitize_filename(filename)
            link = save_asset(payload, asset_subdir, safe_fn, dst, dst_root)
            attachments.append((safe_fn, len(payload), link))
        elif ctype == "text/html":
            try:
                html_parts.append(part.get_content())
            except Exception:
                raw = part.get_payload(decode=True) or b""
                html_parts.append(raw.decode("utf-8", errors="replace"))
        elif ctype == "text/plain":
            try:
                plain_parts.append(part.get_content())
            except Exception:
                raw = part.get_payload(decode=True) or b""
                plain_parts.append(raw.decode("utf-8", errors="replace"))

    sections = ["\n".join(header_lines)]
    if html_parts:
        joined_html = "\n".join(html_parts)
        try:
            body_md, html_flags, _ = convert_html_string(
                joined_html,
                dst=dst,
                dst_root=dst_root,
                asset_subdir=asset_subdir,
                options=options,
                cid_map=cid_map,
                include_title=False,
            )
            sections.append(body_md)
            flags.extend(html_flags)
        except Exception:
            if plain_parts:
                sections.append("\n\n".join(p.strip() for p in plain_parts if p.strip()))
            else:
                sections.append(joined_html.strip())
    elif plain_parts:
        sections.append("\n\n".join(p.strip() for p in plain_parts if p.strip()))

    if cid_map:
        flags.append(f"inline_cid_images({len(cid_map)})")
        joined_body = "\n".join(sections)
        extra_cid = [
            f"- ![{cid}]({link})"
            for cid, link in cid_map.items()
            if link not in joined_body
        ]
        if extra_cid:
            sections.append("## 内联图片\n" + "\n".join(extra_cid))

    if attachments:
        flags.append(f"attachments({len(attachments)})")
        att_lines = ["## 附件清单 (Attachments)"]
        for fn, sz, link in attachments:
            att_lines.append(f"- [{fn}]({link}) ({sz:,} bytes)")
        sections.append("\n".join(att_lines))

    note = "eml-native" + (f"; {', '.join(flags)}" if flags else "")
    return "\n\n".join(s for s in sections if s.strip()), flags, note, extra_meta


def convert_msg_rich(
    src: Path,
    dst: Path,
    dst_root: Path,
    asset_subdir: Path,
    md_engine: object | None,
    options: ConvertOptions,
) -> tuple[str, list[str], str, dict[str, object]]:
    """Commercial-safe 2-tier Outlook .msg parser: native olefile (BSD-2-Clause) -> markitdown (MIT) fallback.
    (GPL-3.0 extract-msg is intentionally excluded for commercial distribution compliance.)
    """
    flags: list[str] = []
    extra_meta: dict[str, object] = {}

    # Tier 1: native olefile OLE2 parser
    try:
        import olefile  # type: ignore

        with olefile.OleFileIO(str(src)) as ole:
            def read_prop(prop_id: str) -> str:
                for enc_suffix, dec in (("001F", "utf-16-le"), ("001E", "cp1252")):
                    sname = f"__substg1.0_{prop_id}{enc_suffix}"
                    if ole.exists(sname):
                        raw = ole.openstream(sname).read()
                        try:
                            return raw.decode(dec).rstrip("\x00").strip()
                        except Exception:
                            return raw.decode("utf-8", errors="replace").rstrip("\x00").strip()
                return ""

            def read_binary_prop(prop_id: str) -> bytes:
                sname = f"__substg1.0_{prop_id}0102"
                if ole.exists(sname):
                    return ole.openstream(sname).read()
                return b""

            subject = read_prop("0037") or src.stem
            sender = read_prop("0C1A") or read_prop("0C1F")
            to_addr = read_prop("0E04")
            cc_addr = read_prop("0E03")
            body_txt = read_prop("1000")
            html_raw = read_binary_prop("1013") or read_prop("1013").encode("utf-8")

            extra_meta["doc_title"] = subject
            lines = [f"# {subject}", ""]
            for lbl, val in (("From", sender), ("To", to_addr), ("Cc", cc_addr)):
                if val:
                    lines.append(f"- **{lbl}:** {val}")
            sections = ["\n".join(lines)]

            if html_raw:
                h_str = html_raw.decode("utf-8", errors="replace")
                if "<" in h_str:
                    body_md, h_flags, _ = convert_html_string(h_str, dst, dst_root, asset_subdir, options, include_title=False)
                    sections.append(body_md)
                    flags.extend(h_flags)
                elif body_txt:
                    sections.append(body_txt)
            elif body_txt:
                sections.append(body_txt)

            # Extract attachments under __attach_version1.0_#*
            att_dirs = sorted(
                {entry[0] for entry in ole.listdir() if entry and entry[0].startswith("__attach_version1.0_")}
            )
            att_lines: list[str] = []
            for adir in att_dirs:
                fname = ""
                for prop in ("3707", "3704"):
                    for enc_suffix, dec in (("001F", "utf-16-le"), ("001E", "cp1252")):
                        p = f"{adir}/__substg1.0_{prop}{enc_suffix}"
                        if ole.exists(p):
                            fname = ole.openstream(p).read().decode(dec, errors="replace").rstrip("\x00").strip()
                            if fname:
                                break
                    if fname:
                        break
                data_path = f"{adir}/__substg1.0_37010102"
                if ole.exists(data_path):
                    blob = ole.openstream(data_path).read()
                    safe_fn = sanitize_filename(fname or f"attach_{len(att_lines)+1}.bin")
                    link = save_asset(blob, asset_subdir, safe_fn, dst, dst_root)
                    att_lines.append(f"- [{safe_fn}]({link}) ({len(blob):,} bytes)")
            if att_lines:
                flags.append(f"attachments({len(att_lines)})")
                sections.append("## 附件清单 (Attachments)\n" + "\n".join(att_lines))

            if body_txt or html_raw or att_lines:
                return "\n\n".join(sections), flags, "msg-olefile", extra_meta
    except Exception:
        pass

    # Tier 3: markitdown fallback
    if md_engine is not None:
        res = md_engine.convert(str(src))  # type: ignore[attr-defined]
        txt = getattr(res, "text_content", None) or str(res)
        return txt, ["msg_markitdown_fallback"], "markitdown", extra_meta
    raise RuntimeError("Could not parse .msg file (install extract-msg or markitdown)")
