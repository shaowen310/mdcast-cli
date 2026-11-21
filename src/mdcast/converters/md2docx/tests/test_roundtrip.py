"""Round-trip tests: Markdown → DOCX → Markdown.

These verify the symmetry contract between ``md2docx`` and ``docx2md``:
converting a Markdown document to Word and back must be *idempotent* — the
second pass produces exactly the same Markdown as the first.
"""

from __future__ import annotations

from pathlib import Path

from mdcast.converters.docx2md import convert as docx2md
from mdcast.converters.md2docx import convert as md2docx

_FIXTURE = """<!-- Page 1 -->
# Document Title

Intro paragraph with **bold**, *italic* and `code` text.

<!-- Page 2 -->
## Second Section

A paragraph with a [link](https://example.com) inside.
"""


def _normalize(md_text: str) -> str:
    """Normalise Markdown for comparison.

    ``docx2md`` terminates every document with a ``---`` line (the document's
    section properties) and separates blocks with blank lines. Both are
    formatting details of the converter, not content.
    """
    lines = [line.rstrip() for line in md_text.splitlines()]
    # Drop the trailing document-end marker and trailing blank lines.
    while lines and not lines[-1]:
        _ = lines.pop()
    if lines and lines[-1] == "---":
        _ = lines.pop()
    while lines and not lines[-1]:
        _ = lines.pop()
    # Collapse runs of blank lines.
    collapsed: list[str] = []
    for line in lines:
        if not line and collapsed and not collapsed[-1]:
            continue
        collapsed.append(line)
    return "\n".join(collapsed)


def test_roundtrip_is_idempotent(tmp_path: Path):
    md_file = tmp_path / "doc.md"
    _ = md_file.write_text(_FIXTURE, encoding="utf-8")

    docx_file = md2docx(md_file, tmp_path / "doc.docx")
    md_once, _ = docx2md(docx_file, tmp_path / "once.md")

    docx_file2 = md2docx(md_once, tmp_path / "doc2.docx")
    md_twice, _ = docx2md(docx_file2, tmp_path / "twice.md")

    assert _normalize(md_once.read_text(encoding="utf-8")) == _normalize(
        md_twice.read_text(encoding="utf-8")
    )


def test_roundtrip_preserves_headings(tmp_path: Path):
    md_file = tmp_path / "doc.md"
    _ = md_file.write_text(_FIXTURE, encoding="utf-8")

    docx_file = md2docx(md_file, tmp_path / "doc.docx")
    md_once, _ = docx2md(docx_file, tmp_path / "once.md")
    text = md_once.read_text(encoding="utf-8")

    assert "# Document Title" in text
    assert "## Second Section" in text
    # ``docx2md`` regenerates one anchor per heading.
    assert "<!-- Page 1 -->" in text
    assert "<!-- Page 2 -->" in text


def test_roundtrip_preserves_inline_formatting(tmp_path: Path):
    md_file = tmp_path / "doc.md"
    _ = md_file.write_text(_FIXTURE, encoding="utf-8")

    docx_file = md2docx(md_file, tmp_path / "doc.docx")
    md_once, _ = docx2md(docx_file, tmp_path / "once.md")
    text = md_once.read_text(encoding="utf-8")

    assert "**bold**" in text
    assert "*italic*" in text
    assert "`code`" in text
    assert "[link](https://example.com)" in text


def test_flanking_space_does_not_accumulate(tmp_path: Path):
    """``docx2md`` adds a protective space around punctuation-bordered
    emphasis. ``md2docx`` must remove it again, otherwise every round trip
    would add another space."""
    md_file = tmp_path / "doc.md"
    _ = md_file.write_text("**（重要）**\n", encoding="utf-8")

    docx_file = md2docx(md_file, tmp_path / "doc.docx")
    md_once, _ = docx2md(docx_file, tmp_path / "once.md")

    docx_file2 = md2docx(md_once, tmp_path / "doc2.docx")
    md_twice, _ = docx2md(docx_file2, tmp_path / "twice.md")

    text_once = md_once.read_text(encoding="utf-8")
    text_twice = md_twice.read_text(encoding="utf-8")
    assert text_once.count(" ") == text_twice.count(" ")


def test_default_output_path_uses_stem(tmp_path: Path):
    md_file = tmp_path / "report.md"
    _ = md_file.write_text("# Hi\n", encoding="utf-8")
    out = md2docx(md_file)
    assert out == tmp_path / "report.docx"
    assert out.exists()


def test_missing_input_raises(tmp_path: Path):
    try:
        _ = md2docx(tmp_path / "nope.md")
    except FileNotFoundError:
        return
    raise AssertionError("expected FileNotFoundError")
