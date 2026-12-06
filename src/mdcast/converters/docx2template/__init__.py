"""docx2template converter — build a reusable format template from a DOCX.

The generated template keeps the source document's styles, numbering, theme,
headers/footers, media, section properties and Word TOC field. Only the
replaceable main body is removed and marked with insertion bookmarks.
"""

from .converter import convert

__all__ = ["convert"]
