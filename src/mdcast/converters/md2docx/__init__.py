"""md2docx converter — Convert Markdown files to Word (.docx).

Mirrors the deterministic output contract of the sibling ``docx2md`` converter
so that a Markdown document produced by ``docx2md`` converts back into an
equivalent Word document (and vice versa) without loss of structure.

A DOCX template produced by ``mdcast docx2template`` can be supplied to keep
the source document's original formatting.

Usage:
    from mdcast.converters.md2docx import convert
    convert('input.md', 'output.docx')
    convert('input.md', 'output.docx', template='template.docx')
"""

from __future__ import annotations

from pathlib import Path

from . import template as _template_module
from .converter import convert as _convert

__all__ = ["convert"]


def convert(
    input_path: str | Path,
    output_path: str | Path | None = None,
    *,
    template: str | Path | None = None,
) -> Path:
    """Convert Markdown to DOCX, optionally through a reusable template."""
    if template is not None:
        source = Path(input_path)
        target = Path(output_path) if output_path else source.with_suffix(".docx")
        return _template_module.convert_with_template(source, target, Path(template))
    return _convert(input_path, output_path)
