"""CLI coverage for the template workflow."""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from docx import Document

from mdcast.cli import main


def test_cli_docx2template_and_md2docx(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    source = tmp_path / "source.docx"
    doc = Document()
    _ = doc.add_heading("Start", 1)
    _ = doc.add_paragraph("Body paragraph")
    doc.save(str(source))

    main(
        [
            "docx2template",
            str(source),
            str(tmp_path / "template.docx"),
            "--content-start",
            "Start",
        ]
    )
    payload = json.loads(capsys.readouterr().out)
    template = Path(payload["template_path"])
    assert template.exists()

    md = tmp_path / "source.md"
    _ = md.write_text("# Start\n\nBody paragraph\n", encoding="utf-8")

    main(
        [
            "md2docx",
            str(md),
            str(tmp_path / "out.docx"),
            "--template",
            str(template),
        ]
    )
    payload = json.loads(capsys.readouterr().out)
    out = Path(payload["docx_path"])
    assert out.exists()
    assert "Body paragraph" in [p.text for p in Document(str(out)).paragraphs]


def test_cli_docx2md_accepts_toc_placeholder(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    source = tmp_path / "source.docx"
    doc = Document()
    _ = doc.add_paragraph("Plain paragraph")
    doc.save(str(source))

    main(
        [
            "docx2md",
            str(source),
            str(tmp_path / "out.md"),
            "--toc-placeholder",
            "<!-- TOC -->",
        ]
    )
    payload = json.loads(capsys.readouterr().out)
    assert Path(payload["md_path"]).exists()
