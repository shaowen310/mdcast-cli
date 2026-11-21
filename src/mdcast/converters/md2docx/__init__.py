"""md2docx converter — Convert Markdown files to Word (.docx).

Mirrors the deterministic output contract of the sibling ``docx2md`` converter
so that a Markdown document produced by ``docx2md`` converts back into an
equivalent Word document (and vice versa) without loss of structure.

Usage:
    from mdcast.converters.md2docx import convert
    convert('input.md', 'output.docx')
"""

from .converter import convert

__all__ = ["convert"]
