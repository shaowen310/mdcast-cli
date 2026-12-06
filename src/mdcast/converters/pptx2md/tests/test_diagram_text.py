"""Tests for text extraction on diagram-rendered slides."""

from __future__ import annotations

from pathlib import Path
from typing import Any, cast

import pytest
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.util import Inches

from mdcast.converters.pptx2md import converter as pptx2md

_BREADCRUMB = "Master Data > Shipping Information > Warehouse Information"


def _diagram_pptx(path: Path) -> None:
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[1])

    title = slide.shapes.title
    assert title is not None
    title.text = "1.1 Warehouse"
    content = cast(Any, slide.placeholders[1])
    content.text = _BREADCRUMB
    # Full-width placeholder above a small flowchart: it has no left-side gap.
    content.left, content.top = Inches(0.8), Inches(1.3)
    content.width, content.height = Inches(11.0), Inches(4.9)

    left_node = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(5.0), Inches(6.4), Inches(1.2), Inches(0.4)
    )
    left_node.text = "Node A"
    right_node = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(7.0), Inches(6.4), Inches(1.2), Inches(0.4)
    )
    right_node.text = "Node B"
    _ = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Inches(6.2), Inches(6.6), Inches(7.0), Inches(6.6)
    )

    prs.save(str(path))


def _patch_renderer(monkeypatch: pytest.MonkeyPatch) -> None:
    def fake_render(
        _src: str, asset_root: Path, diagram_pages: set[int]
    ) -> dict[int, str]:
        rendered: dict[int, str] = {}
        for page in sorted(diagram_pages):
            name = f"slide-{page:02d}.png"
            Image.new("RGB", (2, 2), "white").save(asset_root / name)
            rendered[page] = name
        return rendered

    def no_crop(*_args: object, **_kwargs: object) -> None:
        return None

    monkeypatch.setattr(pptx2md, "_render_slides_via_libreoffice", fake_render)
    monkeypatch.setattr(pptx2md, "_crop_rendered_image_to_bbox", no_crop)
    monkeypatch.setattr(pptx2md, "_crop_rendered_image", no_crop)


def test_full_width_text_above_diagram_is_preserved(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    src = tmp_path / "diagram.pptx"
    _diagram_pptx(src)
    _patch_renderer(monkeypatch)

    md_path, _ = pptx2md.convert(str(src), str(tmp_path / "out" / "diagram.md"))
    markdown = Path(md_path).read_text(encoding="utf-8")

    assert "## 1.1 Warehouse" in markdown
    assert _BREADCRUMB in markdown
    assert markdown.index("## 1.1 Warehouse") < markdown.index(_BREADCRUMB)
    assert "Node A" not in markdown
    assert "Node B" not in markdown
