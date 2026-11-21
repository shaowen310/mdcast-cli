"""Unit tests for the inline mapping of the md2docx converter.

These tests exercise the Markdown → Word run mapping directly, without
touching the file system. They verify the symmetry with ``docx2md``: bold,
italic, inline code (Courier New), hyperlinks, and the removal of the
protective spaces ``docx2md`` adds around punctuation-bordered emphasis.
"""

from __future__ import annotations

from docx import Document
from docx.text.hyperlink import Hyperlink
from docx.text.paragraph import Paragraph
from markdown_it import MarkdownIt

from mdcast.converters.md2docx.converter import (
    CODE_FONT,
    _render_inline,  # pyright: ignore[reportPrivateUsage]
    _safe_href,  # pyright: ignore[reportPrivateUsage]
)


def _paragraph_for(md_text: str) -> Paragraph:
    """Render *md_text* as a single paragraph and return it."""
    md = MarkdownIt("commonmark")
    tokens = md.parse(md_text)
    doc = Document()
    for tok in tokens:
        if tok.type == "inline":
            paragraph = doc.add_paragraph()
            _render_inline(paragraph, tok.children)
            return paragraph
    raise AssertionError(f"No inline content found for {md_text!r}")


def _hyperlinks(paragraph: Paragraph) -> list[Hyperlink]:
    """Return the hyperlinks of *paragraph*.

    ``python-docx`` exposes hyperlinks through ``iter_inner_content()``,
    which yields the runs *and* the hyperlinks of a paragraph in document
    order. Using that public API avoids reaching into the XML tree, whose
    accessors are untyped.
    """
    return [
        item
        for item in paragraph.iter_inner_content()
        if isinstance(item, Hyperlink)
    ]


def test_bold():
    paragraph = _paragraph_for("**x**")
    assert len(paragraph.runs) == 1
    assert paragraph.runs[0].text == "x"
    assert paragraph.runs[0].bold is True
    assert paragraph.runs[0].italic is None


def test_italic():
    paragraph = _paragraph_for("*x*")
    assert paragraph.runs[0].italic is True
    assert paragraph.runs[0].bold is None


def test_bold_italic():
    paragraph = _paragraph_for("***x***")
    assert paragraph.runs[0].bold is True
    assert paragraph.runs[0].italic is True


def test_inline_code_uses_courier_new():
    paragraph = _paragraph_for("`x`")
    assert paragraph.runs[0].text == "x"
    assert paragraph.runs[0].font.name == CODE_FONT


def test_code_overrides_bold():
    """``docx2md`` renders a code-styled run as a code span regardless of any
    other emphasis, so the code font must win over bold here too."""
    paragraph = _paragraph_for("**`x`**")
    assert paragraph.runs[0].font.name == CODE_FONT
    assert not paragraph.runs[0].bold


def test_plain_text_keeps_surrounding_text():
    paragraph = _paragraph_for("a **b** c")
    assert [r.text for r in paragraph.runs] == ["a ", "b", " c"]
    assert paragraph.runs[1].bold is True


def test_softbreak_becomes_space():
    paragraph = _paragraph_for("a\nb")
    assert paragraph.text == "a b"


def test_hyperlink_creates_hyperlink_element():
    paragraph = _paragraph_for("[t](http://example.com)")
    hyperlinks = _hyperlinks(paragraph)
    assert len(hyperlinks) == 1
    # The link text lives inside the hyperlink element, not in a plain run.
    assert paragraph.runs == []
    assert hyperlinks[0].text == "t"
    assert hyperlinks[0].address == "http://example.com"


def test_hyperlink_relationship_is_external():
    paragraph = _paragraph_for("[t](http://example.com)")
    rels = [
        rel
        for rel in paragraph.part.rels.values()
        if rel.reltype.endswith("/hyperlink")
    ]
    assert len(rels) == 1
    assert rels[0].target_ref == "http://example.com"
    assert rels[0].is_external is True


def test_flanking_space_before_emphasis_is_stripped():
    """``docx2md`` emits ``" **（重要）** "`` for a punctuation-bordered bold
    run; the protective spaces must be removed again."""
    paragraph = _paragraph_for(" **（重要）** ")
    assert [r.text for r in paragraph.runs] == ["（重要）"]
    assert paragraph.runs[0].bold is True


def test_flanking_space_after_emphasis_is_stripped():
    paragraph = _paragraph_for("**（重要）** ")
    assert [r.text for r in paragraph.runs] == ["（重要）"]


def test_regular_space_around_emphasis_is_kept():
    """A space that is part of the sentence (not the flanking artefact) must
    survive."""
    paragraph = _paragraph_for("前 **重要** 后")
    assert [r.text for r in paragraph.runs] == ["前 ", "重要", " 后"]


def test_ascii_punctuation_flanking_space_is_stripped():
    paragraph = _paragraph_for(" **(note)** ")
    assert [r.text for r in paragraph.runs] == ["(note)"]


def test_empty_href_is_not_linked():
    """``[t]()`` has no target — it must not create a hyperlink element
    pointing nowhere."""
    paragraph = _paragraph_for("[t]()")
    assert _hyperlinks(paragraph) == []
    assert paragraph.text == "t"


def test_script_bearing_scheme_never_becomes_a_link():
    """A script-bearing URL must not become a clickable relationship.

    ``markdown-it``'s own ``validateLink`` already rejects these schemes, so
    the source is kept as literal text rather than being linked.
    """
    for url in (
        "javascript:alert1",
        "vbscript:msgbox",
        "data:text/html;base64,PHNjcmlwdD4=",
    ):
        paragraph = _paragraph_for(f"[t]({url})")
        assert _hyperlinks(paragraph) == [], url
        # The text is never dropped, whatever happens to the link.
        assert "t" in paragraph.text, url


def test_safe_href_rejects_dangerous_and_empty_targets():
    """Unit-level check of the second-layer guard."""
    assert _safe_href("") == ""
    assert _safe_href("   ") == ""
    assert _safe_href("javascript:alert1") == ""
    assert _safe_href("JavaScript:alert1") == ""
    assert _safe_href("vbscript:x") == ""
    assert _safe_href("data:text/html,x") == ""


def test_safe_href_keeps_legitimate_targets():
    assert _safe_href("https://example.com") == "https://example.com"
    assert _safe_href("mailto:a@b.c") == "mailto:a@b.c"
    assert _safe_href("notes/a:b") == "notes/a:b"
    assert _safe_href("/relative/path") == "/relative/path"
    assert _safe_href("#anchor") == "#anchor"


def test_legitimate_schemes_are_linked():
    for url in (
        "https://example.com",
        "http://example.com",
        "mailto:someone@example.com",
        "ftp://example.com/f.txt",
    ):
        paragraph = _paragraph_for(f"[t]({url})")
        hyperlinks = _hyperlinks(paragraph)
        assert len(hyperlinks) == 1, url
        assert hyperlinks[0].address == url, url


def test_colon_in_path_is_not_treated_as_scheme():
    """A colon inside a path is not a scheme separator."""
    paragraph = _paragraph_for("[t](notes/a:b)")
    hyperlinks = _hyperlinks(paragraph)
    assert len(hyperlinks) == 1
    assert hyperlinks[0].address == "notes/a:b"


def test_nested_emphasis_is_matched():
    """Nested emphasis spans must be paired correctly."""
    paragraph = _paragraph_for("**bold *italic* end**")
    bold_runs = [r for r in paragraph.runs if r.bold]
    italic_runs = [r for r in paragraph.runs if r.italic]
    assert any(r.text == "italic" for r in italic_runs)
    assert any(r.text == "bold " for r in bold_runs)
