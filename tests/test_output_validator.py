"""Tests for the deterministic-output validator and its CLI."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from mdcast.cli import main
from mdcast.validator import (
    ValidationError,
    assert_valid_output,
    validate_output,
)


def _write_md(
    tmp_path: Path, relative_name: str, text: str, *, images: tuple[str, ...] = ()
) -> Path:
    """Write a Markdown fixture plus any referenced image files."""
    path = tmp_path / relative_name
    path.parent.mkdir(parents=True, exist_ok=True)
    for image in images:
        target = path.parent / image
        _ = target.parent.mkdir(parents=True, exist_ok=True)
        _ = target.write_bytes(b"png")
    _ = path.write_text(text, encoding="utf-8")
    return path


def test_valid_docx_output_and_folder_input(tmp_path: Path) -> None:
    md_path = _write_md(
        tmp_path,
        "report/report.md",
        "# Title\n\n<!-- Page 1 -->\n\n![Image](img/a.png)\n\n"
        + "<!-- Page 2 -->\n\nBody\n",
        images=("img/a.png",),
    )

    report = validate_output(md_path)

    assert report.ok
    assert report.kind == "docx2md"
    assert report.anchors == (1, 2)
    assert report.image_refs == ("img/a.png",)
    assert validate_output(md_path.parent).ok


def test_valid_pptx_output_with_angle_bracketed_image_ref(tmp_path: Path) -> None:
    md_path = _write_md(
        tmp_path,
        "deck/deck.md",
        "# Deck\n\n<!-- Slide 1 -->\n\n![Image](<img/my img.png> \"caption\")\n",
        images=("img/my img.png",),
    )

    report = validate_output(md_path)

    assert report.ok
    assert report.kind == "pptx2md"
    assert report.image_refs == ("img/my img.png",)


def test_duplicate_anchor_is_rejected(tmp_path: Path) -> None:
    md_path = _write_md(
        tmp_path, "bad.md", "<!-- Page 1 -->\n\ntext\n\n<!-- Page 1 -->\n"
    )

    report = validate_output(md_path)

    assert not report.ok
    assert report.anchors == (1, 1)
    assert any("duplicate anchor" in str(issue) for issue in report.issues)


def test_non_increasing_anchors_are_rejected(tmp_path: Path) -> None:
    md_path = _write_md(
        tmp_path, "bad.md", "<!-- Slide 3 -->\n<!-- Slide 1 -->\n<!-- Slide 2 -->\n"
    )

    report = validate_output(md_path)

    assert not report.ok
    assert report.anchors == (3, 1, 2)
    assert any("does not increase after 3" in str(issue) for issue in report.issues)


def test_unresolvable_and_non_relative_images_are_rejected(tmp_path: Path) -> None:
    md_path = _write_md(
        tmp_path,
        "deck.md",
        "<!-- Slide 1 -->\n"
        + "![missing](img/missing.png)\n"
        + "![remote](https://example.com/a.png)\n"
        + "![absolute](/tmp/a.png)\n",
    )

    report = validate_output(md_path)

    assert not report.ok
    messages = [str(issue) for issue in report.issues]
    assert any("image reference not found: img/missing.png" in m for m in messages)
    assert any("must be a local relative path" in m for m in messages)
    assert any("must be relative: /tmp/a.png" in m for m in messages)


def test_missing_or_mixed_anchors_are_rejected(tmp_path: Path) -> None:
    no_anchors = _write_md(tmp_path, "plain.md", "# No anchors here\n")
    mixed = _write_md(
        tmp_path, "mixed.md", "<!-- Page 1 -->\n<!-- Slide 1 -->\n"
    )

    no_anchor_report = validate_output(no_anchors)
    mixed_report = validate_output(mixed)

    assert any("no anchor comments found" in str(i) for i in no_anchor_report.issues)
    assert any("mixed anchor kinds" in str(i) for i in mixed_report.issues)


def test_explicit_kind_is_enforced(tmp_path: Path) -> None:
    md_path = _write_md(tmp_path, "deck.md", "<!-- Slide 1 -->\n")

    report = validate_output(md_path, kind="docx2md")

    assert not report.ok
    assert any("no <!-- Page N --> anchors found" in str(i) for i in report.issues)
    with pytest.raises(ValueError):
        _ = validate_output(md_path, kind="xlsx2md")


def test_assert_valid_output_raises_with_report(tmp_path: Path) -> None:
    md_path = _write_md(tmp_path, "bad.md", "<!-- Page 1 -->\n<!-- Page 1 -->\n")

    with pytest.raises(ValidationError) as exc_info:
        _ = assert_valid_output(md_path)

    assert not exc_info.value.report.ok
    assert "duplicate anchor" in str(exc_info.value)


def test_folder_without_or_multiple_markdown_files_is_rejected(tmp_path: Path) -> None:
    empty = tmp_path / "empty"
    empty.mkdir()
    multiple = tmp_path / "multiple"
    multiple.mkdir()
    _ = _write_md(multiple, "a.md", "<!-- Page 1 -->\n")
    _ = _write_md(multiple, "b.md", "<!-- Page 1 -->\n")

    empty_report = validate_output(empty)
    multiple_report = validate_output(multiple)

    assert any("no .md file found" in str(i) for i in empty_report.issues)
    assert any("multiple .md files found" in str(i) for i in multiple_report.issues)


def test_cli_success_and_failure(capsys: pytest.CaptureFixture[str], tmp_path: Path) -> None:
    good = _write_md(
        tmp_path,
        "good.md",
        "<!-- Slide 1 -->\n",
    )
    main(["validate", str(good)])
    success = json.loads(capsys.readouterr().out)
    assert success["ok"] is True

    bad = _write_md(tmp_path, "bad.md", "<!-- Page 1 -->\n<!-- Page 1 -->\n")
    with pytest.raises(SystemExit) as exc_info:
        main(["validate", str(bad), "--kind", "docx2md"])
    assert exc_info.value.code == 1
    captured = capsys.readouterr()
    assert json.loads(captured.out)["ok"] is False
    assert "duplicate anchor" in captured.err


def test_validates_real_converter_output(tmp_path: Path) -> None:
    from docx import Document
    from PIL import Image
    from pptx import Presentation
    from pptx.util import Inches

    from mdcast.converters.docx2md import convert as docx2md
    from mdcast.converters.pptx2md import convert as pptx2md

    image = tmp_path / "source.png"
    Image.new("RGB", (8, 8), "blue").save(image)

    docx_path = tmp_path / "report.docx"
    document = Document()
    _ = document.add_heading("Title", 0)
    _ = document.add_picture(str(image), width=Inches(1))
    _ = document.save(str(docx_path))
    docx_md, _ = docx2md(str(docx_path))
    assert validate_output(docx_md).ok

    pptx_path = tmp_path / "deck.pptx"
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    _ = slide.shapes.add_picture(
        str(image), Inches(1), Inches(1), width=Inches(1)
    )
    _ = presentation.save(str(pptx_path))
    pptx_md, _ = pptx2md(str(pptx_path))
    assert validate_output(pptx_md).ok
