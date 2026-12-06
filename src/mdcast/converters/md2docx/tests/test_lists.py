"""Tests for real Word list numbering in md2docx/docx2md."""

from __future__ import annotations

from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.document import Document as DocumentType
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

from mdcast.converters.docx2md import convert as docx2md
from mdcast.converters.docx2template import convert as docx2template
from mdcast.converters.md2docx import convert as md2docx
from mdcast.converters.md2docx.lists import (
    find_num_id_in_document,
    set_list_numbering,
)

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _list_info(doc: DocumentType) -> list[tuple[str, str, str]]:
    """Return ``(text, numId, ilvl)`` for every numbered paragraph."""
    result: list[tuple[str, str, str]] = []
    for paragraph in doc.paragraphs:
        num_pr = paragraph._p.find(  # pyright: ignore[reportPrivateUsage]
            qn("w:pPr") + "/" + qn("w:numPr")
        )
        if num_pr is None:
            continue
        num = num_pr.find(qn("w:numId"))
        ilvl = num_pr.find(qn("w:ilvl"))
        result.append(
            (
                paragraph.text,
                (num.get(qn("w:val")) or "") if num is not None else "",
                (ilvl.get(qn("w:val")) or "") if ilvl is not None else "",
            )
        )
    return result


def test_no_template_bullet_and_ordered_lists_use_numPr(tmp_path: Path):
    md = tmp_path / "lists.md"
    _ = md.write_text(
        "- alpha\n- beta\n\n1. first\n2. second\n",
        encoding="utf-8",
    )

    out = md2docx(md, tmp_path / "out.docx")
    info = _list_info(Document(str(out)))

    assert [text for text, _, _ in info] == ["alpha", "beta", "first", "second"]
    assert [level for _, _, level in info] == ["0", "0", "0", "0"]
    assert info[0][1] != info[2][1]


def test_no_template_nested_and_loose_lists(tmp_path: Path):
    md = tmp_path / "lists.md"
    _ = md.write_text(
        "- parent\n  - child\n\n1. first\n\n   continuation\n\n2. second\n",
        encoding="utf-8",
    )

    out = md2docx(md, tmp_path / "out.docx")
    info = _list_info(Document(str(out)))

    assert [text for text, _, _ in info] == [
        "parent",
        "child",
        "first",
        "continuation",
        "second",
    ]
    assert [level for _, _, level in info] == ["0", "1", "0", "0", "0"]


def test_no_template_ordered_list_restart_creates_override(tmp_path: Path):
    md = tmp_path / "lists.md"
    _ = md.write_text("3. three\n4. four\n", encoding="utf-8")

    out = md2docx(md, tmp_path / "out.docx")
    with ZipFile(out) as archive:
        numbering = archive.read("word/numbering.xml").decode("utf-8")

    assert 'w:startOverride w:val="3"' in numbering
    info = _list_info(Document(str(out)))
    assert [text for text, _, _ in info] == ["three", "four"]


def test_template_mode_uses_template_numbering(tmp_path: Path):
    source = tmp_path / "source.docx"
    doc = Document()
    _ = doc.add_heading("Start", 1)

    bullet_id = find_num_id_in_document(doc, ordered=False)
    ordered_id = find_num_id_in_document(doc, ordered=True)
    assert bullet_id is not None
    assert ordered_id is not None

    bullet = doc.add_paragraph("old bullet")
    set_list_numbering(bullet._p, bullet_id, 0)  # pyright: ignore[reportPrivateUsage]
    ordered = doc.add_paragraph("old ordered")
    set_list_numbering(ordered._p, ordered_id, 0)  # pyright: ignore[reportPrivateUsage]
    child = doc.add_paragraph("old child")
    set_list_numbering(child._p, bullet_id, 1)  # pyright: ignore[reportPrivateUsage]
    doc.save(str(source))

    template = docx2template(source, tmp_path / "template.docx", content_start="Start")
    md = tmp_path / "source.md"
    _ = md.write_text(
        "# Start\n\n- alpha\n  - child\n\n1. first\n2. second\n", encoding="utf-8"
    )

    out = md2docx(md, tmp_path / "out.docx", template=template)
    info = _list_info(Document(str(out)))

    assert [text for text, _, _ in info] == ["alpha", "child", "first", "second"]
    assert [level for _, _, level in info] == ["0", "1", "0", "0"]
    assert info[0][1] == str(bullet_id)
    assert info[1][1] == str(bullet_id)
    assert info[2][1] == str(ordered_id)


def test_docx2md_resolves_ordered_and_bullet_lists(tmp_path: Path):
    source = tmp_path / "source.docx"
    doc = Document()
    bullet_id = find_num_id_in_document(doc, ordered=False)
    ordered_id = find_num_id_in_document(doc, ordered=True)
    assert bullet_id is not None
    assert ordered_id is not None

    bullet_paragraph: Paragraph = doc.add_paragraph("alpha")
    set_list_numbering(bullet_paragraph._p, bullet_id, 0)  # pyright: ignore[reportPrivateUsage]
    ordered_paragraph: Paragraph = doc.add_paragraph("one")
    set_list_numbering(ordered_paragraph._p, ordered_id, 0)  # pyright: ignore[reportPrivateUsage]
    doc.save(str(source))

    md_path, _ = docx2md(source, tmp_path / "out.md")
    text = md_path.read_text(encoding="utf-8")

    assert "- alpha" in text
    assert "1. one" in text
