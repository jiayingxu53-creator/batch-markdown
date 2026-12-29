"""Comprehensive automated test suite for batch-markdown v3."""

from __future__ import annotations

import base64
from email.message import EmailMessage
import io
import json
from pathlib import Path
import sqlite3
import sys
import tarfile
import tempfile
import unittest
import zipfile

SCRIPTS_DIR = Path(__file__).resolve().parent.parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import batch_to_md  # noqa: E402
from converters.common import ConvertOptions  # noqa: E402


def _make_png_bytes(color: tuple[int, int, int] = (20, 120, 220), size: tuple[int, int] = (64, 48)) -> bytes:
    from PIL import Image  # type: ignore

    buf = io.BytesIO()
    Image.new("RGB", size, color).save(buf, format="PNG")
    return buf.getvalue()


def _make_minimal_pdf(text_lines: list[str], with_table: bool = False) -> bytes:
    """Build a valid single-page PDF 1.4 with optional drawn table grid."""
    ops: list[str] = ["BT", "/F1 12 Tf"]
    y = 740
    for line in text_lines:
        esc = line.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
        ops.append(f"1 0 0 1 50 {y} Tm ({esc}) Tj")
        y -= 18
    ops.append("ET")
    if with_table:
        # Draw a 2x2 table grid below text
        t_top = y - 20
        t_bot = t_top - 40
        ops.extend([
            "0.5 w",
            f"50 {t_top} 200 -40 re S",
            f"50 {t_top - 20} m 250 {t_top - 20} l S",
            f"150 {t_top} m 150 {t_bot} l S",
            "BT", "/F1 10 Tf",
            f"1 0 0 1 60 {t_top - 14} Tm (ColA) Tj",
            f"1 0 0 1 160 {t_top - 14} Tm (ColB) Tj",
            f"1 0 0 1 60 {t_top - 34} Tm (Val1) Tj",
            f"1 0 0 1 160 {t_top - 34} Tm (Val2) Tj",
            "ET",
        ])
    stream = "\n".join(ops).encode("latin-1")

    objs: list[bytes] = [
        b"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n",
        b"2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n",
        (
            b"3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
            b"/Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R "
            b"/Annots [6 0 R] >>\nendobj\n"
        ),
        b"4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n",
        b"5 0 obj\n<< /Length " + str(len(stream)).encode("ascii") + b" >>\nstream\n" + stream + b"\nendstream\nendobj\n",
        b"6 0 obj\n<< /Type /Annot /Subtype /Text /Rect [400 720 420 740] /Contents (Review PDF note) >>\nendobj\n",
    ]
    out = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for obj in objs:
        offsets.append(len(out))
        out.extend(obj)
    xref_pos = len(out)
    out.extend(f"xref\n0 {len(objs) + 1}\n".encode("ascii"))
    out.extend(b"0000000000 65535 f \n")
    for off in offsets[1:]:
        out.extend(f"{off:010d} 00000 n \n".encode("ascii"))
    out.extend(
        f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii")
    )
    return bytes(out)


def _create_synthetic_docx(path: Path) -> None:
    png = _make_png_bytes((200, 50, 50))
    doc_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Spec Title</w:t></w:r></w:p>
    <w:p>
      <w:r><w:t>Hello </w:t></w:r>
      <w:ins><w:r><w:t>inserted</w:t></w:r></w:ins>
      <w:del><w:r><w:delText>removed</w:delText></w:r></w:del>
      <w:r><w:commentReference w:id="1"/></w:r>
      <w:r><w:footnoteReference w:id="1"/></w:r>
    </w:p>
    <w:p>
      <m:oMathPara>
        <m:oMath>
          <m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f>
          <m:r><m:t>+</m:t></m:r>
          <m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup>
        </m:oMath>
      </m:oMathPara>
    </w:p>
    <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>First ordered</w:t></w:r></w:p>
    <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Second ordered</w:t></w:r></w:p>
    <w:p>
      <w:r><w:drawing><a:blip r:embed="rIdImg1"/></w:drawing></w:r>
    </w:p>
    <w:p>
      <mc:AlternateContent>
        <mc:Choice Requires="wps">
          <w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>Choice Textbox Only</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r>
        </mc:Choice>
        <mc:Fallback>
          <w:r><w:pict><w:txbxContent><w:p><w:r><w:t>Fallback Duplicate</w:t></w:r></w:p></w:txbxContent></w:pict></w:r>
        </mc:Fallback>
      </mc:AlternateContent>
    </w:p>
    <w:tbl>
      <w:tr>
        <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>MergedHeader</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>L1</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>R1</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>"""
    numbering_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="10">
    <w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="10"/></w:num>
</w:numbering>"""
    comments_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="1" w:author="Alice" w:date="2026-12-01T10:00:00Z">
    <w:p><w:r><w:t>Check this wording</w:t></w:r></w:p>
  </w:comment>
</w:comments>"""
    footnotes_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:id="1"><w:p><w:r><w:t>Footnote body text</w:t></w:r></w:p></w:footnote>
</w:footnotes>"""
    rels_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
</Relationships>"""
    core_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
                   xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>DOCX Meta Title</dc:title>
  <dc:creator>Bob</dc:creator>
</cp:coreProperties>"""
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("word/document.xml", doc_xml)
        zf.writestr("word/numbering.xml", numbering_xml)
        zf.writestr("word/comments.xml", comments_xml)
        zf.writestr("word/footnotes.xml", footnotes_xml)
        zf.writestr("word/_rels/document.xml.rels", rels_xml)
        zf.writestr("word/media/image1.png", png)
        zf.writestr("docProps/core.xml", core_xml)


def _create_synthetic_xlsx(path: Path) -> None:
    import openpyxl  # type: ignore
    from openpyxl.comments import Comment  # type: ignore
    from openpyxl.drawing.image import Image as XLImage  # type: ignore

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.merge_cells("A1:B1")
    ws["A1"] = "Report Header"
    ws["A2"] = 10
    ws["B2"] = 20
    ws["A3"] = "=SUM(A2:B2)"
    ws["A3"].comment = Comment("Sum formula note", "Reviewer")
    ws["B3"] = "OpenAI"
    ws["B3"].hyperlink = "https://example.com"
    ws.row_dimensions[2].hidden = True
    ws.column_dimensions["C"].hidden = True
    ws["C1"] = "HiddenColVal"

    img_buf = io.BytesIO(_make_png_bytes((30, 180, 90)))
    ws.add_image(XLImage(img_buf), "A5")

    ws_hidden = wb.create_sheet("Secret")
    ws_hidden.sheet_state = "hidden"
    ws_hidden["A1"] = "Hidden sheet data"
    wb.save(str(path))


def _create_synthetic_pptx(path: Path) -> None:
    from pptx import Presentation  # type: ignore
    from pptx.util import Inches  # type: ignore

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = "Deck Title"
    tb = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(4), Inches(1))
    p = tb.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = "Docs Link"
    r.hyperlink.address = "https://example.org"

    tbl_shape = slide.shapes.add_table(2, 2, Inches(1), Inches(3.2), Inches(4), Inches(1.5))
    tbl_shape.table.cell(0, 0).merge(tbl_shape.table.cell(0, 1))
    tbl_shape.table.cell(0, 0).text = "Merged PPT Header"
    tbl_shape.table.cell(1, 0).text = "A"
    tbl_shape.table.cell(1, 1).text = "B"

    img_buf = io.BytesIO(_make_png_bytes((150, 80, 200)))
    slide.shapes.add_picture(img_buf, Inches(5.5), Inches(2), width=Inches(1))
    slide.notes_slide.notes_text_frame.text = "Presenter secret note"

    # Hidden slide
    slide2 = prs.slides.add_slide(prs.slide_layouts[5])
    slide2.shapes.title.text = "Hidden Slide Title"
    slide2._element.set("show", "0")

    prs.save(str(path))

    # Inject SmartArt diagram & slide comment into pptx ZIP
    with zipfile.ZipFile(path, "a") as zf:
        zf.writestr(
            "ppt/commentAuthors.xml",
            '<p:cmAuthorLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:cmAuthor id="1" name="Carol"/></p:cmAuthorLst>',
        )
        zf.writestr(
            "ppt/comments/comment1.xml",
            '<p:cmLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            '<p:cm authorId="1" dt="2026-12-02T09:00:00Z"><p:text>PPT comment body</p:text></p:cm>'
            '</p:cmLst>',
        )
        zf.writestr(
            "ppt/diagrams/data1.xml",
            '<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:t>StepOne</a:t><a:t>StepTwo</a:t></dgm:dataModel>',
        )
        # Update slide1.xml.rels cleanly by rebuilding zip
    buf = io.BytesIO()
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(buf, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "ppt/slides/_rels/slide1.xml.rels":
                txt = data.decode("utf-8").replace(
                    "</Relationships>",
                    '<Relationship Id="rIdCm1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments/comment1.xml"/>'
                    '<Relationship Id="rIdDgm1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData" Target="../diagrams/data1.xml"/>'
                    "</Relationships>",
                )
                data = txt.encode("utf-8")
            zout.writestr(item, data)
    path.write_bytes(buf.getvalue())


def _create_synthetic_odf(root: Path) -> None:
    png = _make_png_bytes((10, 200, 200))
    # ODT
    odt_content = """<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
  xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
  xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
  xmlns:xlink="http://www.w3.org/1999/xlink"
  xmlns:dc="http://purl.org/dc/elements/1.1/">
  <office:body><office:text>
    <text:h text:outline-level="1">ODT Heading</text:h>
    <text:p>ODT paragraph<office:annotation><dc:creator>Dan</dc:creator><text:p>ODT note</text:p></office:annotation></text:p>
    <text:p><draw:frame><draw:image xlink:href="Pictures/pic.png"/></draw:frame></text:p>
    <table:table>
      <table:table-row><table:table-cell table:number-columns-spanned="2"><text:p>SpanHdr</text:p></table:table-cell></table:table-row>
      <table:table-row><table:table-cell><text:p>C1</text:p></table:table-cell><table:table-cell><text:p>C2</text:p></table:table-cell></table:table-row>
    </table:table>
  </office:text></office:body>
</office:document-content>"""
    with zipfile.ZipFile(root / "sample.odt", "w") as zf:
        zf.writestr("content.xml", odt_content)
        zf.writestr("Pictures/pic.png", png)

    # ODS
    ods_content = """<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
  xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">
  <office:body><office:spreadsheet>
    <table:table table:name="Metrics">
      <table:table-row>
        <table:table-cell><text:p>Item</text:p></table:table-cell>
        <table:table-cell><text:p>Value</text:p></table:table-cell>
      </table:table-row>
      <table:table-row>
        <table:table-cell><text:p>Alpha</text:p></table:table-cell>
        <table:table-cell table:formula="of:=SUM([.B2:.B2])"><text:p>42</text:p></table:table-cell>
      </table:table-row>
    </table:table>
  </office:spreadsheet></office:body>
</office:document-content>"""
    with zipfile.ZipFile(root / "sample.ods", "w") as zf:
        zf.writestr("content.xml", ods_content)

    # ODP
    odp_content = """<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
  xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
  xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0">
  <office:body><office:presentation>
    <draw:page draw:name="IntroSlide">
      <draw:frame><draw:text-box><text:p>ODP Body Text</text:p></draw:text-box></draw:frame>
      <presentation:notes><draw:frame><draw:text-box><text:p>ODP Speaker Note</text:p></draw:text-box></draw:frame></presentation:notes>
    </draw:page>
  </office:presentation></office:body>
</office:document-content>"""
    with zipfile.ZipFile(root / "sample.odp", "w") as zf:
        zf.writestr("content.xml", odp_content)


def _create_synthetic_epub(path: Path) -> None:
    png = _make_png_bytes((240, 180, 0))
    container = """<?xml version="1.0"?>
<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">
  <rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles>
</container>"""
    opf = """<?xml version="1.0" encoding="UTF-8"?>
<package xmlns="http://www.idpf.org/2007/opf" version="3.0">
  <metadata xmlns:dc="http://purl.org/dc/elements/1.1/">
    <dc:title>Test EPUB Book</dc:title><dc:creator>Eve</dc:creator>
  </metadata>
  <manifest>
    <item id="ch1" href="ch1.xhtml" media-type="application/xhtml+xml"/>
    <item id="img1" href="images/cover.png" media-type="image/png"/>
  </manifest>
  <spine><itemref idref="ch1"/></spine>
</package>"""
    ch1 = """<html><body><h1>Chapter One</h1><p>EPUB content line.</p><img src="images/cover.png"/></body></html>"""
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("META-INF/container.xml", container)
        zf.writestr("OEBPS/content.opf", opf)
        zf.writestr("OEBPS/ch1.xhtml", ch1)
        zf.writestr("OEBPS/images/cover.png", png)


def _create_synthetic_rtf(path: Path) -> None:
    png_hex = _make_png_bytes((90, 90, 250)).hex()
    # Includes CP936 GBK bytes for "中文" (d6 d0 ce c4), Unicode \u2605? (star), and embedded PNG
    rtf = (
        r"{\rtf1\ansi\ansicpg936\uc1"
        r"{\fonttbl{\f0 SimSun;}}"
        r"Hello \'d6\'d0\'ce\'c4 \u9733? \par "
        r"CellA \cell CellB \row "
        rf"{{\pict\pngblip {png_hex}}}"
        r"}"
    )
    path.write_bytes(rtf.encode("latin-1"))


def _create_synthetic_xmind(path: Path) -> None:
    png = _make_png_bytes((0, 150, 150))
    content = [{
        "id": "s1",
        "title": "MainSheet",
        "rootTopic": {
            "id": "t1",
            "title": "Root Idea",
            "labels": ["core"],
            "markers": [{"markerId": "priority-1"}],
            "image": {"src": "xap:resources/logo.png"},
            "notes": {"plain": {"content": "Line1\nLine2"}},
            "children": {
                "attached": [{"id": "t2", "title": "Child Topic"}],
                "detached": [{"id": "t3", "title": "Floating"}],
            },
        },
        "relationships": [{"end1Id": "t1", "end2Id": "t2", "title": "depends"}],
    }]
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("content.json", json.dumps(content, ensure_ascii=False))
        zf.writestr("resources/logo.png", png)


class BatchMarkdownV3Test(unittest.TestCase):
    def setUp(self) -> None:
        self.td = tempfile.TemporaryDirectory()
        self.root = Path(self.td.name)
        self.src = self.root / "src"
        self.out = self.root / "out"
        self.src.mkdir()

    def tearDown(self) -> None:
        self.td.cleanup()

    def _run_and_read(self, rel_name: str, extra_args: list[str] | None = None) -> tuple[str, Path]:
        args = [str(self.src), "--out", str(self.out), *(extra_args or [])]
        rc = batch_to_md.main(args)
        self.assertEqual(rc, 0)
        md_path = self.out / rel_name
        self.assertTrue(md_path.exists(), f"Expected output not found: {md_path}")
        return md_path.read_text(encoding="utf-8"), md_path

    def test_full_multiformat_batch_and_manifest(self) -> None:
        # 1. DOCX
        _create_synthetic_docx(self.src / "spec.docx")
        # 2. XLSX
        _create_synthetic_xlsx(self.src / "sheet.xlsx")
        # 3. PPTX
        _create_synthetic_pptx(self.src / "deck.pptx")
        # 4. PDF
        (self.src / "doc.pdf").write_bytes(
            _make_minimal_pdf(["Hello PDF World", "Line Two Data"], with_table=True)
        )
        # 5. ODT / ODS / ODP
        _create_synthetic_odf(self.src)
        # 6. EPUB
        _create_synthetic_epub(self.src / "book.epub")
        # 7. RTF
        _create_synthetic_rtf(self.src / "note.rtf")
        # 8. HTML & MHTML
        b64_png = base64.b64encode(_make_png_bytes((255, 0, 0))).decode("ascii")
        html_doc = (
            '<html><head><title>PageTitle</title><meta name="author" content="Zed"/></head><body>'
            '<nav><a href="/home">NavHome</a></nav>'
            '<p>Body text</p>'
            f'<img src="data:image/png;base64,{b64_png}"/>'
            '<video src="https://example.com/v.mp4"></video>'
            '<svg width="100" height="50" viewBox="0 0 100 50"><rect x="0" y="0" width="100" height="50" fill="none"/><text x="10" y="25">SVGLabel</text></svg>'
            '<table><tr><th colspan="2">SpanH</th></tr><tr><td>1</td><td>2</td></tr></table>'
            '</body></html>'
        )
        (self.src / "page.html").write_text(html_doc, encoding="utf-8")
        mhtml_msg = EmailMessage()
        mhtml_msg["Subject"] = "MHTML Test"
        mhtml_msg.set_content(
            '<html><body><h1>MHTML Body</h1><img src="cid:mimg1"/></body></html>',
            subtype="html",
        )
        mhtml_msg.add_related(
            _make_png_bytes((0, 255, 0)), maintype="image", subtype="png", cid="<mimg1>"
        )
        (self.src / "snap.mhtml").write_bytes(mhtml_msg.as_bytes())
        # 9. EML & IPYNB
        eml_msg = EmailMessage()
        eml_msg["Subject"] = "邮件标题测试"
        eml_msg["From"] = "sender@example.com"
        eml_msg["To"] = "rcpt@example.com"
        eml_msg.set_content("<p>Email HTML body</p><img src='cid:ecid1'/>", subtype="html")
        eml_msg.add_related(_make_png_bytes((1, 2, 3)), maintype="image", subtype="png", cid="<ecid1>")
        eml_msg.add_attachment(b"attach-content", maintype="text", subtype="plain", filename="extra.txt")
        (self.src / "mail.eml").write_bytes(eml_msg.as_bytes())

        nb = {
            "metadata": {"kernelspec": {"language": "python"}},
            "cells": [
                {"cell_type": "markdown", "source": ["## NB Title\n"]},
                {
                    "cell_type": "code",
                    "execution_count": 1,
                    "metadata": {"tags": ["smoke"]},
                    "source": ["print('hi')\n"],
                    "outputs": [
                        {"output_type": "stream", "name": "stdout", "text": ["hi\n"]},
                        {"output_type": "display_data", "data": {"image/png": b64_png, "text/latex": ["$E=mc^2$"]}},
                        {"output_type": "error", "ename": "ValueError", "evalue": "boom", "traceback": ["\x1b[31mValueError: boom\x1b[0m"]},
                    ],
                },
            ],
        }
        (self.src / "nb.ipynb").write_text(json.dumps(nb), encoding="utf-8")
        # 10. XMind
        _create_synthetic_xmind(self.src / "map.xmind")
        # 11. SQLite, ICS, VCF, OPML, SRT, PNG, PY, CSV
        db_path = self.src / "data.sqlite"
        conn = sqlite3.connect(str(db_path))
        conn.execute("CREATE TABLE users (id INTEGER PRIMARY KEY, name TEXT)")
        conn.execute("INSERT INTO users (name) VALUES ('Alice'), ('Bob')")
        conn.commit()
        conn.close()
        (self.src / "cal.ics").write_text(
            "BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nSUMMARY:Launch Meeting\r\nDTSTART:20261224T090000Z\r\nLOCATION:Room A\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n",
            encoding="utf-8",
        )
        (self.src / "contacts.vcf").write_text(
            "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Jane Doe\r\nEMAIL:jane@example.com\r\nTEL:+123456\r\nEND:VCARD\r\n",
            encoding="utf-8",
        )
        (self.src / "feeds.opml").write_text(
            '<?xml version="1.0"?><opml><head><title>My Feeds</title></head><body><outline text="Tech" xmlUrl="https://example.com/rss"/></body></opml>',
            encoding="utf-8",
        )
        (self.src / "sub.srt").write_text(
            "1\n00:00:01,000 --> 00:00:03,000\nHello Subtitle\n",
            encoding="utf-8",
        )
        (self.src / "pic.png").write_bytes(_make_png_bytes((50, 50, 50), (32, 24)))
        (self.src / "script.py").write_text("x = 1\n", encoding="utf-8")
        (self.src / "table.csv").write_text("a,b\n1,2\n3,4\n", encoding="utf-8")
        # 12. ZIP (with UTF-8 Chinese filename + junk) & TAR.GZ (with path-traversal entry)
        with zipfile.ZipFile(self.src / "bundle.zip", "w") as zf:
            zf.writestr("说明.txt", "GBK zip content".encode("utf-8"))
            zf.writestr("~$lock.docx", b"junk")
        with tarfile.open(self.src / "bundle.tar.gz", "w:gz") as tf:
            good_data = b"Safe tar text"
            ti_good = tarfile.TarInfo("folder/safe.txt")
            ti_good.size = len(good_data)
            tf.addfile(ti_good, io.BytesIO(good_data))
            bad_data = b"evil"
            ti_bad = tarfile.TarInfo("../escape.txt")
            ti_bad.size = len(bad_data)
            tf.addfile(ti_bad, io.BytesIO(bad_data))

        # Run full batch conversion with --workers 2
        rc = batch_to_md.main([str(self.src), "--out", str(self.out), "--workers", "2"])
        self.assertEqual(rc, 0)

        # Assertions: DOCX
        docx_md = (self.out / "spec.md").read_text(encoding="utf-8")
        self.assertIn("source_sha256:", docx_md)
        self.assertIn('doc_title: "DOCX Meta Title"', docx_md)
        self.assertIn("<ins>inserted</ins>", docx_md)
        self.assertIn("~~removed~~", docx_md)
        self.assertIn(r"\frac{a}{b}", docx_md)
        self.assertIn("{x}^{2}", docx_md)
        self.assertIn("1. First ordered", docx_md)
        self.assertIn("2. Second ordered", docx_md)
        self.assertIn("Choice Textbox Only", docx_md)
        self.assertNotIn("Fallback Duplicate", docx_md)
        self.assertIn('colspan="2"', docx_md)
        self.assertIn("Check this wording", docx_md)
        self.assertIn("Footnote body text", docx_md)
        self.assertIn("image1.png", docx_md)

        # Assertions: XLSX
        xlsx_md = (self.out / "sheet.md").read_text(encoding="utf-8")
        self.assertIn("=SUM(A2:B2)", xlsx_md)
        self.assertIn("Sum formula note", xlsx_md)
        self.assertIn("https://example.com", xlsx_md)
        self.assertIn("[隐藏工作表]", xlsx_md)
        self.assertIn("[隐藏行]", xlsx_md)
        self.assertIn("隐藏列", xlsx_md)
        self.assertIn("Data_img1.png", xlsx_md)

        # Assertions: PPTX
        pptx_md = (self.out / "deck.md").read_text(encoding="utf-8")
        self.assertIn("[Docs Link](https://example.org)", pptx_md)
        self.assertIn('colspan="2"', pptx_md)
        self.assertIn("Presenter secret note", pptx_md)
        self.assertIn("[隐藏页]", pptx_md)
        self.assertIn("PPT comment body", pptx_md)
        self.assertIn("StepOne → StepTwo", pptx_md)
        self.assertIn("slide1_img1.png", pptx_md)

        # Assertions: PDF
        pdf_md = (self.out / "doc.md").read_text(encoding="utf-8")
        self.assertIn("Hello PDF World", pdf_md)
        self.assertIn("ColA", pdf_md)
        self.assertIn("Review PDF note", pdf_md)

        # Assertions: ODF
        odt_md = (self.out / "sample_odt.md").read_text(encoding="utf-8")
        self.assertIn("# ODT Heading", odt_md)
        self.assertIn("ODT note", odt_md)
        self.assertIn('colspan="2"', odt_md)
        self.assertIn("pic.png", odt_md)
        ods_md = (self.out / "sample_ods.md").read_text(encoding="utf-8")
        self.assertIn("Metrics", ods_md)
        self.assertIn("42", ods_md)
        odp_md = (self.out / "sample_odp.md").read_text(encoding="utf-8")
        self.assertIn("ODP Body Text", odp_md)
        self.assertIn("ODP Speaker Note", odp_md)

        # Assertions: EPUB & RTF
        epub_md = (self.out / "book.md").read_text(encoding="utf-8")
        self.assertIn("Test EPUB Book", epub_md)
        self.assertIn("Chapter One", epub_md)
        self.assertIn("cover.png", epub_md)
        rtf_md = (self.out / "note.md").read_text(encoding="utf-8")
        self.assertIn("中文", rtf_md)
        self.assertIn("★", rtf_md)

        # Also directly verify zero-dependency pure-Python RTF parser (GBK + Unicode + table + \pict PNG)
        from converters.odf_epub_rtf import convert_rtf_rich
        pure_rtf_md, pure_rtf_flags, _, _ = convert_rtf_rich(
            self.src / "note.rtf",
            self.out / "note_pure.md",
            self.out,
            Path("note_pure"),
            com_converter=None,
        )
        self.assertIn("中文", pure_rtf_md)
        self.assertIn("★", pure_rtf_md)
        self.assertIn("CellA", pure_rtf_md)
        self.assertIn("rtf_img_1.png", pure_rtf_md)
        self.assertIn("embedded_media(1)", pure_rtf_flags)

        # Assertions: HTML & MHTML
        html_md = (self.out / "page.md").read_text(encoding="utf-8")
        self.assertIn("NavHome", html_md)  # preserved by default
        self.assertIn("SVGLabel", html_md)
        self.assertIn("inline_svg_1.svg", html_md)
        self.assertIn("https://example.com/v.mp4", html_md)
        self.assertIn('colspan="2"', html_md)
        mhtml_md = (self.out / "snap.md").read_text(encoding="utf-8")
        self.assertIn("MHTML Body", mhtml_md)
        self.assertIn("mhtml_img_1.png", mhtml_md)

        # Assertions: EML & IPYNB & XMind
        eml_md = (self.out / "mail.md").read_text(encoding="utf-8")
        self.assertIn("邮件标题测试", eml_md)
        self.assertIn("extra.txt", eml_md)
        nb_md = (self.out / "nb.md").read_text(encoding="utf-8")
        self.assertIn("[tags: smoke]", nb_md)
        self.assertIn("$E=mc^2$", nb_md)
        self.assertIn("ValueError: boom", nb_md)
        self.assertIn("cell2_out2.png", nb_md)
        xmind_md = (self.out / "map.md").read_text(encoding="utf-8")
        self.assertIn("Root Idea", xmind_md)
        self.assertIn("logo.png", xmind_md)
        self.assertIn("Root Idea → Child Topic", xmind_md)

        # Assertions: SQLite, ICS, VCF, OPML, SRT, PNG, PY, CSV
        db_md = (self.out / "data.md").read_text(encoding="utf-8")
        self.assertIn("CREATE TABLE users", db_md)
        self.assertIn("Alice", db_md)
        self.assertIn("Launch Meeting", (self.out / "cal.md").read_text(encoding="utf-8"))
        self.assertIn("Jane Doe", (self.out / "contacts.md").read_text(encoding="utf-8"))
        self.assertIn("[Tech](https://example.com/rss)", (self.out / "feeds.md").read_text(encoding="utf-8"))
        self.assertIn("Hello Subtitle", (self.out / "sub.md").read_text(encoding="utf-8"))
        pic_md = (self.out / "pic.md").read_text(encoding="utf-8")
        self.assertIn("image_width: 32", pic_md)
        self.assertIn("```python", (self.out / "script.md").read_text(encoding="utf-8"))
        self.assertIn("row_count: 3", (self.out / "table.md").read_text(encoding="utf-8"))

        # Assertions: Archives
        from converters.archives import _decode_zip_member_name
        gbk_zi = zipfile.ZipInfo("说明.txt".encode("gb18030").decode("cp437"))
        gbk_zi.flag_bits = 0
        self.assertEqual(_decode_zip_member_name(gbk_zi), "说明.txt")

        zip_md = (self.out / "bundle.md").read_text(encoding="utf-8")
        self.assertIn("说明.txt", zip_md)
        self.assertIn("GBK zip content", zip_md)
        self.assertNotIn("~$lock.docx", zip_md)
        tar_md = (self.out / "bundle.tar.md").read_text(encoding="utf-8")
        self.assertIn("Safe tar text", tar_md)
        self.assertIn("archive_unsafe_entry_skipped", tar_md)
        self.assertNotIn("evil", tar_md)

        # Manifest v3
        manifest = (self.out / "_MANIFEST.md").read_text(encoding="utf-8")
        self.assertIn("批量 Markdown 转换清单 v3", manifest)
        self.assertIn("按解析引擎统计", manifest)
        self.assertIn("失败 `0`", manifest)

    def test_single_file_and_cli_flags(self) -> None:
        # Single-file -> explicit .md path
        sample = self.src / "hello.txt"
        sample.write_text("single file content", encoding="utf-8")
        target_md = self.root / "single_out" / "result.md"
        rc = batch_to_md.main([str(sample), "--out", str(target_md), "--no-frontmatter"])
        self.assertEqual(rc, 0)
        txt = target_md.read_text(encoding="utf-8")
        self.assertNotIn("---", txt)
        self.assertIn("single file content", txt)

        # Dry-run
        rc_dry = batch_to_md.main([str(self.src), "--out", str(self.out), "--dry-run"])
        self.assertEqual(rc_dry, 0)
        self.assertFalse(self.out.exists())

        # Clean-stale & incremental reuse
        rc1 = batch_to_md.main([str(self.src), "--out", str(self.out)])
        self.assertEqual(rc1, 0)
        orphan = self.out / "orphan.md"
        orphan.write_text("stale", encoding="utf-8")
        rc2 = batch_to_md.main([str(self.src), "--out", str(self.out), "--clean-stale"])
        self.assertEqual(rc2, 0)
        self.assertFalse(orphan.exists())
        manifest = (self.out / "_MANIFEST.md").read_text(encoding="utf-8")
        self.assertIn("已存在(复用) `1`", manifest)
        self.assertIn("已清理残留文件**: `1`", manifest)

    def test_html_strip_nav_flag(self) -> None:
        (self.src / "nav.html").write_text(
            "<html><body><nav>DropMe</nav><main><p>KeepMe</p></main></body></html>",
            encoding="utf-8",
        )
        md, _ = self._run_and_read("nav.md", ["--strip-nav"])
        self.assertNotIn("DropMe", md)
        self.assertIn("KeepMe", md)

    def test_zip_inner_doc_com_passthrough(self) -> None:
        """Verify archives run on main thread with active ComConverter for inner .doc files."""
        from unittest import mock

        # Build a .zip containing a fake .doc entry
        with zipfile.ZipFile(self.src / "legacy_pack.zip", "w") as zf:
            zf.writestr("inner_contract.doc", b"fake-legacy-doc-bytes")

        real_docx_path = self.root / "converted_inner.docx"
        _create_synthetic_docx(real_docx_path)

        called_with: list[str] = []

        def fake_to_modern(self_com: object, src_p: Path, tmpdir: Path) -> Path:
            called_with.append(src_p.suffix.lower())
            out_p = tmpdir / "converted_inner.docx"
            out_p.write_bytes(real_docx_path.read_bytes())
            return out_p

        with mock.patch.object(batch_to_md.ComConverter, "to_modern_temp", autospec=True, side_effect=fake_to_modern):
            md, _ = self._run_and_read("legacy_pack.md", ["--workers", "2"])

        self.assertEqual(called_with, [".doc"])
        self.assertIn("Spec Title", md)
        self.assertIn(r"\frac{a}{b}", md)

    def test_pdf_pypdfium2_page_count_and_scanned_fallback(self) -> None:
        """Verify pdf-native falls back to pypdfium2 for page_count and scanned_pdf when pdfplumber fails or text is empty."""
        from unittest import mock

        # Build a 2-page blank (scanned-like) PDF with zero text
        blank_pdf = (
            b"%PDF-1.4\n"
            b"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n"
            b"2 0 obj\n<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>\nendobj\n"
            b"3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] >>\nendobj\n"
            b"4 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] >>\nendobj\n"
            b"xref\n0 5\n0000000000 65535 f \n0000000009 00000 n \n0000000058 00000 n \n"
            b"0000000123 00000 n \n0000000192 00000 n \n"
            b"trailer\n<< /Size 5 /Root 1 0 R >>\nstartxref\n261\n%%EOF\n"
        )
        (self.src / "scan2.pdf").write_bytes(blank_pdf)

        # Case A: pdfplumber raises an exception -> pypdfium2 must still provide page_count=2 and scanned_pdf(2/2)
        import pdfplumber  # type: ignore

        with mock.patch.object(pdfplumber, "open", side_effect=RuntimeError("broken pdfplumber")):
            md, _ = self._run_and_read("scan2.md", ["--overwrite"])
        self.assertIn("page_count: 2", md)
        self.assertIn("scanned_pdf(2/2)", md)
        self.assertIn("pdfplumber_fallback(RuntimeError)", md)

    def test_commercial_license_compliance_and_embedded_packages(self) -> None:
        """Ensure zero AGPL/GPL imports (fitz / extract_msg) and vendored pypdf + rapidocr are available."""
        conv_dir = SCRIPTS_DIR / "converters"
        for py_file in conv_dir.glob("*.py"):
            src_txt = py_file.read_text(encoding="utf-8")
            self.assertNotIn("import fitz", src_txt, f"AGPL fitz found in {py_file.name}")
            self.assertNotIn("import extract_msg", src_txt, f"GPL extract_msg found in {py_file.name}")

        self.assertTrue((SCRIPTS_DIR / "vendor" / "pypdf").is_dir())
        import pypdf  # noqa: F401
        import rapidocr_onnxruntime  # noqa: F401


if __name__ == "__main__":
    unittest.main()
