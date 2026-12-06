"""Tests for replacing Word TOC fields with a Markdown placeholder."""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from mdcast.converters.docx2md import convert as docx2md

_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def _field_run(paragraph: Paragraph, kind: str, *, dirty: bool = False) -> None:
    run: Run = paragraph.add_run()
    field = OxmlElement("w:fldChar")
    field.set(qn("w:fldCharType"), kind)
    if dirty:
        field.set(qn("w:dirty"), "true")
    run._r.append(field)  # pyright: ignore[reportPrivateUsage]


def _instruction_run(paragraph: Paragraph, instruction: str) -> None:
    run: Run = paragraph.add_run()
    node = OxmlElement("w:instrText")
    node.set(_XML_SPACE, "preserve")
    node.text = instruction
    run._r.append(node)  # pyright: ignore[reportPrivateUsage]


def _source_docx(path: Path) -> Path:
    doc = Document()
    _ = doc.add_heading("TABLE OF CONTENTS", 0)

    paragraph = doc.add_paragraph()
    _field_run(paragraph, "begin", dirty=True)
    _instruction_run(paragraph, ' TOC \\o "1-3" \\h \\u ')
    _field_run(paragraph, "separate")

    # Nested fields must not terminate the outer TOC field early.
    _field_run(paragraph, "begin")
    _instruction_run(paragraph, " HYPERLINK \\l _Toc1 ")
    _field_run(paragraph, "separate")
    _ = paragraph.add_run("Cached entry")
    _field_run(paragraph, "end")

    _field_run(paragraph, "begin")
    _instruction_run(paragraph, " PAGEREF _Toc1 \\h ")
    _field_run(paragraph, "separate")
    _ = paragraph.add_run("4")
    _field_run(paragraph, "end")

    _field_run(paragraph, "end")

    _ = doc.add_heading("Body Start", 1)
    _ = doc.add_paragraph("Hello world")
    doc.save(str(path))
    return path


def test_toc_field_becomes_placeholder(tmp_path: Path):
    source = _source_docx(tmp_path / "source.docx")
    md_path, _ = docx2md(source, tmp_path / "out.md")
    text = md_path.read_text(encoding="utf-8")

    assert "<!-- TOC -->" in text
    assert "Cached entry" not in text
    assert "# TABLE OF CONTENTS" in text
    assert "# Body Start" in text
    assert text.count("<!-- TOC -->") == 1


def test_cached_toc_can_be_kept_explicitly(tmp_path: Path):
    source = _source_docx(tmp_path / "source.docx")
    md_path, _ = docx2md(source, tmp_path / "keep.md", toc_placeholder=None)
    text = md_path.read_text(encoding="utf-8")

    assert "<!-- TOC -->" not in text
    assert "Cached entry" in text
