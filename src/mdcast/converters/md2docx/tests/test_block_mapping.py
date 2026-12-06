"""Unit tests for the block-level mapping of the md2docx converter."""

from __future__ import annotations

from typing import Any

from docx import Document
from markdown_it import MarkdownIt

from mdcast.converters.md2docx.converter import (
    CODE_FONT,
    _render_blocks,  # pyright: ignore[reportPrivateUsage]
)


def _doc_for(md_text: str):
    """Render *md_text* into a fresh document and return it."""
    md = MarkdownIt("commonmark")
    doc = Document()
    _render_blocks(doc, md.parse(md_text))
    return doc


def _style_name(paragraph: Any) -> str | None:
    """Return the paragraph's style name, or ``None`` when it has no style.

    ``python-docx`` types ``Paragraph.style`` as optional — a paragraph whose
    style id cannot be resolved has no style object at all — so the attribute
    access has to be guarded rather than assumed.
    """
    style = paragraph.style
    return style.name if style is not None else None


def test_heading_levels_map_to_word_styles():
    doc = _doc_for(
        "# One\n\n## Two\n\n### Three\n\n#### Four\n\n##### Five\n\n###### Six\n"
    )
    styles = [_style_name(p) for p in doc.paragraphs]
    assert styles == [
        "Heading 1",
        "Heading 2",
        "Heading 3",
        "Heading 4",
        "Heading 5",
        "Heading 6",
    ]


def test_paragraph_uses_normal_style():
    doc = _doc_for("Hello")
    assert _style_name(doc.paragraphs[0]) == "Normal"
    assert doc.paragraphs[0].text == "Hello"


def test_first_page_anchor_does_not_break():
    """The first anchor marks the document title, which already starts the
    first page — a break there would produce a blank leading page."""
    doc = _doc_for("<!-- Page 1 -->\n\n# Title\n")
    assert doc.paragraphs[0].paragraph_format.page_break_before is None


def test_page_anchor_breaks_before_next_block():
    doc = _doc_for("# Title\n\n<!-- Page 2 -->\n\n## Second\n")
    second = doc.paragraphs[1]
    assert _style_name(second) == "Heading 2"
    assert second.paragraph_format.page_break_before is True


def test_page_break_is_not_applied_to_first_paragraph():
    doc = _doc_for("Intro\n\n<!-- Page 2 -->\n\n# Next\n")
    assert doc.paragraphs[0].paragraph_format.page_break_before is None
    assert doc.paragraphs[1].paragraph_format.page_break_before is True


def test_thematic_break_becomes_bottom_border():
    doc = _doc_for("a\n\n---\n\nb\n")
    rule = doc.paragraphs[1]
    # ``ParagraphFormat`` exposes no border API, so the underlying XML has to
    # be inspected directly. ``xml`` yields a plain string, which keeps the
    # check free of untyped element access.
    rule_xml = rule._p.xml  # pyright: ignore[reportPrivateUsage]
    assert "w:pBdr" in rule_xml
    assert "w:bottom" in rule_xml


def test_trailing_thematic_break_is_skipped():
    """``docx2md`` emits a trailing ``---`` for the document's section
    properties; it must not become a visible rule."""
    doc = _doc_for("a\n\n---\n")
    assert len(doc.paragraphs) == 1
    assert doc.paragraphs[0].text == "a"


def test_fenced_code_block_is_monospaced():
    doc = _doc_for("```\nfoo()\n```\n")
    para = doc.paragraphs[0]
    assert para.runs[0].font.name == CODE_FONT
    assert para.text == "foo()"


def test_list_content_is_preserved_as_real_word_list():
    doc = _doc_for("- one\n- two\n")
    paragraphs = doc.paragraphs
    assert [p.text for p in paragraphs] == ["one", "two"]
    assert all("w:numPr" in p._p.xml for p in paragraphs)  # pyright: ignore[reportPrivateUsage]


def test_ordered_list_content_is_preserved_as_real_word_list():
    doc = _doc_for("1. one\n2. two\n")
    paragraphs = doc.paragraphs
    assert [p.text for p in paragraphs] == ["one", "two"]
    assert all("w:numPr" in p._p.xml for p in paragraphs)  # pyright: ignore[reportPrivateUsage]


def test_table_content_is_preserved_as_text():
    """GFM tables are not enabled in the parser, so they degrade to plain
    paragraphs — the text must survive."""
    doc = _doc_for("| a | b |\n|---|---|\n| 1 | 2 |\n")
    assert doc.paragraphs
    # Every cell value must still be present in the degraded output.
    assert any(
        all(marker in p.text for marker in ("a", "b", "1", "2"))
        for p in doc.paragraphs
    )


def test_image_alt_text_is_preserved():
    doc = _doc_for("![alt text](img.png)\n")
    assert "alt text" in doc.paragraphs[0].text
