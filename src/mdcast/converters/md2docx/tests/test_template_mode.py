"""Tests for rendering Markdown into a reusable DOCX template."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import Any, cast
from zipfile import ZipFile

import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.text.run import Run
from lxml import etree
from PIL import Image

from mdcast.converters.docx2md import convert as docx2md
from mdcast.converters.docx2template import convert as docx2template
from mdcast.converters.md2docx import convert as md2docx
from mdcast.converters.md2docx.template import load_template

_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _field(paragraph: Paragraph, kind: str) -> None:
    run: Run = paragraph.add_run()
    node = OxmlElement("w:fldChar")
    node.set(qn("w:fldCharType"), kind)
    run._r.append(node)  # pyright: ignore[reportPrivateUsage]


def _source_docx(
    path: Path, *, with_image: bool = False, with_table: bool = False
) -> Path:
    doc = Document()
    _ = doc.add_paragraph("Front matter")

    toc = doc.add_paragraph()
    _field(toc, "begin")
    run: Run = toc.add_run()
    instruction = OxmlElement("w:instrText")
    instruction.set(_XML_SPACE, "preserve")
    instruction.text = ' TOC \\o "1-3" \\h \\u '
    run._r.append(instruction)  # pyright: ignore[reportPrivateUsage]
    _field(toc, "separate")
    _ = toc.add_run("Cached TOC entry")
    _field(toc, "end")

    _ = doc.add_heading("Body Start", 1)
    paragraph = doc.add_paragraph("Hello world")
    paragraph.paragraph_format.page_break_before = True

    if with_image:
        image = BytesIO()
        _ = Image.new("RGB", (2, 2), (0, 0, 255)).save(image, format="PNG")
        _ = image.seek(0)
        _ = doc.add_picture(image)

    if with_table:
        table = doc.add_table(rows=1, cols=2)
        _ = table.cell(0, 0).text = "old a"
        _ = table.cell(0, 1).text = "old b"

    doc.save(str(path))
    return path


def _image_rid(path: Path) -> str:
    doc = Document(str(path))
    for rel in doc.part.rels.values():
        if "image" in rel.reltype:
            return rel.rId
    raise AssertionError("source document has no image relationship")


def _prefix(path: Path) -> list[bytes]:
    """Canonicalised body elements before the mdcast insertion marker."""
    with ZipFile(path) as archive:
        root = etree.fromstring(archive.read("word/document.xml"))
    body = root.find(_W + "body")
    assert body is not None
    elements: list[bytes] = []
    for element in body:
        if (
            element.tag == _W + "bookmarkStart"
            and element.get(_W + "name") == "_mdcast_body_start"
        ):
            break
        dirty_key = _W + "dirty"
        for field in element.iter(_W + "fldChar"):
            if dirty_key in field.attrib:
                del field.attrib[dirty_key]
        elements.append(etree.tostring(element, method="c14n"))
    return elements


def test_template_mode_preserves_toc_and_paragraph_format(tmp_path: Path):
    source = _source_docx(tmp_path / "source.docx")
    template = docx2template(
        source, tmp_path / "template.docx", content_start="Body Start"
    )
    md = tmp_path / "source.md"
    _ = md.write_text(
        "<!-- TOC -->\n\n<!-- Page 1 -->\n# Body Start\n\nHello **world**\n",
        encoding="utf-8",
    )

    out = md2docx(md, tmp_path / "out.docx", template=template)

    assert _prefix(template) == _prefix(out)
    doc = Document(str(out))
    texts = [paragraph.text for paragraph in doc.paragraphs]
    assert texts.count("Body Start") == 1
    assert "Hello world" in texts

    body: Any = cast("Any", doc.element).body
    heading: Any = next(
        element
        for element in body.iter(_W + "p")
        if "".join(t.text or "" for t in element.iter(_W + "t")) == "Body Start"
    )
    p_style: Any = heading.find(_W + "pPr/" + _W + "pStyle")
    assert p_style is not None
    assert p_style.get(_W + "val") == load_template(template).styles["heading1"]

    content = next(paragraph for paragraph in doc.paragraphs if paragraph.text == "Hello world")
    assert content.paragraph_format.page_break_before is True
    assert any(run.bold for run in content.runs if run.text == "world")


def test_template_mode_does_not_duplicate_toc_from_markdown(tmp_path: Path):
    source = _source_docx(tmp_path / "source.docx")
    template = docx2template(
        source, tmp_path / "template.docx", content_start="Body Start"
    )
    md = tmp_path / "source.md"
    _ = md.write_text(
        "**TABLE OF CONTENTS**\n\n<!-- TOC -->\n\n<!-- Page 1 -->\n# Body Start\n",
        encoding="utf-8",
    )

    out = md2docx(md, tmp_path / "out.docx", template=template)
    with ZipFile(out) as archive:
        document = archive.read("word/document.xml").decode("utf-8")

    assert document.count("TOC \\o") == 1
    assert document.count("Cached TOC entry") == 1
    assert "**TABLE OF CONTENTS**" not in document


def test_template_mode_marks_preserved_toc_dirty(tmp_path: Path):
    source = _source_docx(tmp_path / "source.docx")
    template = docx2template(
        source, tmp_path / "template.docx", content_start="Body Start"
    )
    md = tmp_path / "source.md"
    _ = md.write_text("# Body Start\n\nHello world\n", encoding="utf-8")

    out = md2docx(md, tmp_path / "out.docx", template=template)

    with ZipFile(out) as archive:
        document = etree.fromstring(archive.read("word/document.xml"))
        settings = archive.read("word/settings.xml").decode("utf-8")

    dirty_begins = [
        field
        for field in document.iter(_W + "fldChar")
        if field.get(_W + "fldCharType") == "begin"
        and field.get(_W + "dirty") == "true"
    ]
    assert len(dirty_begins) == 1
    assert 'TOC \\o "1-3" \\h \\u' in etree.tostring(
        document, encoding="unicode"
    )
    assert "updateFields" in settings


def test_template_mode_restores_images_and_tables(tmp_path: Path):
    source = _source_docx(tmp_path / "source.docx", with_image=True, with_table=True)
    rid = _image_rid(source)
    template = docx2template(
        source, tmp_path / "template.docx", content_start="Body Start"
    )
    md = tmp_path / "source.md"
    _ = md.write_text(
        "# Body Start\n\n![Image](img/{rid}.png)\n\n| a | b |\n|---|---|\n| 1 | 2 |\n".format(
            rid=rid
        ),
        encoding="utf-8",
    )

    out = md2docx(md, tmp_path / "out.docx", template=template)
    doc = Document(str(out))

    assert len(doc.inline_shapes) == 1
    assert len(doc.tables) == 1
    assert [cell.text for cell in doc.tables[0].rows[0].cells] == ["a", "b"]
    assert [cell.text for cell in doc.tables[0].rows[1].cells] == ["1", "2"]


def test_no_template_placeholder_becomes_word_field(tmp_path: Path):
    md = tmp_path / "source.md"
    _ = md.write_text("# Title\n\n<!-- TOC -->\n\n## Section\n", encoding="utf-8")

    out = md2docx(md, tmp_path / "out.docx")

    with ZipFile(out) as archive:
        document = archive.read("word/document.xml").decode("utf-8")
        settings = archive.read("word/settings.xml").decode("utf-8")
    assert 'TOC \\o "1-3" \\h \\u' in document
    assert 'w:dirty="true"' in document
    assert "updateFields" in settings
    assert "<!-- TOC -->" not in document


_REPO_ROOT = Path(__file__).resolve().parents[5]
_DIGIPLUS_CANDIDATES = (
    _REPO_ROOT
    / "tests"
    / "cache"
    / "Digiplus ERP User Manual - General -v1.docx",
    _REPO_ROOT
    / "tests"
    / "cache"
    / "Digiplus_ERP_User_Manual-General-v1.docx",
)
_DIGIPLUS_DOCX = next(
    (candidate for candidate in _DIGIPLUS_CANDIDATES if candidate.exists()),
    _DIGIPLUS_CANDIDATES[0],
)


@pytest.mark.skipif(not _DIGIPLUS_DOCX.exists(), reason="cached fixture not present")
def test_digiplus_manual_round_trip_preserves_toc_and_images(tmp_path: Path):
    md, _ = docx2md(_DIGIPLUS_DOCX, tmp_path / "manual.md")
    text = md.read_text(encoding="utf-8")
    assert "<!-- TOC -->" in text
    assert "1.1. Logging In" not in text

    template = docx2template(
        _DIGIPLUS_DOCX,
        tmp_path / "template.docx",
        content_start="User Account & Preferences",
    )
    out = md2docx(md, tmp_path / "out.docx", template=template)

    assert _prefix(template) == _prefix(out)
    generated = Document(str(out))
    assert len(generated.inline_shapes) > 0
    assert len(generated.sections) == 2
