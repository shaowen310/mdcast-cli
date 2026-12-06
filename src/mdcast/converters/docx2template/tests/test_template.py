"""Tests for building reusable DOCX format templates."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.text.run import Run
from PIL import Image

from mdcast.converters.docx2template import convert as docx2template

_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def _add_toc_field(paragraph: Paragraph) -> None:
    def field(kind: str) -> None:
        run: Run = paragraph.add_run()
        node = OxmlElement("w:fldChar")
        node.set(qn("w:fldCharType"), kind)
        run._r.append(node)  # pyright: ignore[reportPrivateUsage]

    field("begin")
    run: Run = paragraph.add_run()
    instruction = OxmlElement("w:instrText")
    instruction.set(_XML_SPACE, "preserve")
    instruction.text = ' TOC \\o "1-3" \\h \\u '
    run._r.append(instruction)  # pyright: ignore[reportPrivateUsage]

    field("separate")
    _ = paragraph.add_run("Cached TOC entry")
    field("end")


def _source_docx(path: Path) -> Path:
    doc = Document()
    _ = doc.add_paragraph("Front matter")

    toc = doc.add_paragraph()
    _add_toc_field(toc)

    _ = doc.add_heading("Body Start", 1)
    _ = doc.add_paragraph("Hello world")

    image = BytesIO()
    _ = Image.new("RGB", (2, 2), (255, 0, 0)).save(image, format="PNG")
    _ = image.seek(0)
    _ = doc.add_picture(image)

    table = doc.add_table(rows=2, cols=2)
    _ = table.cell(0, 0).text = "a"
    _ = table.cell(0, 1).text = "b"
    _ = table.cell(1, 0).text = "1"
    _ = table.cell(1, 1).text = "2"
    doc.save(str(path))
    return path


def _template_zip(template: Path) -> tuple[bytes, bytes, bytes]:
    with ZipFile(template) as archive:
        document = archive.read("word/document.xml")
        metadata = next(
            archive.read(name)
            for name in archive.namelist()
            if name.startswith("customXml/item")
            and name.endswith(".xml")
            and b"mdcastTemplate" in archive.read(name)
        )
        rels = archive.read("word/_rels/document.xml.rels")
    return document, metadata, rels


def test_template_keeps_fixed_parts_and_marks_body(tmp_path: Path):
    source = _source_docx(tmp_path / "source.docx")
    template = docx2template(
        source, tmp_path / "template.docx", content_start="Body Start"
    )
    document_xml, metadata_xml, rels_xml = _template_zip(template)

    assert b"Front matter" in document_xml
    assert b"Cached TOC entry" in document_xml
    assert b"Body Start" not in document_xml
    assert b"_mdcast_body_start" in document_xml
    assert b"<w:bookmarkEnd" in document_xml
    assert b"<contentStart>Body Start</contentStart>" in metadata_xml
    assert b'key="heading1"' in metadata_xml
    assert b'key="body"' in metadata_xml
    assert b'key="table:2"' in metadata_xml
    assert b"customXml/item" in rels_xml

    doc = Document(str(template))
    assert len(doc.sections) >= 1
    assert any("customXml" in rel.reltype for rel in doc.part.rels.values())


def test_template_catalogs_images(tmp_path: Path):
    source = _source_docx(tmp_path / "source.docx")
    template = docx2template(source, content_start="Body Start")
    _, metadata_xml, _ = _template_zip(template)

    assert template.name == "source.template.docx"
    assert b"<images>" in metadata_xml
    assert b'id="rId' in metadata_xml
    assert b'cx="' in metadata_xml
