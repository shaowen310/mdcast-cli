"""Shared utilities for the mdcast ``*2md`` converters.

Holds formatting/IO helpers that were previously duplicated across the
individual converters (``docx2md``, ``pptx2md``): text sanitisation, POSIX-style
relative-path computation for Markdown image references, output/asset path
resolution, and asset-directory preparation. Centralising them keeps the
deterministic output contract consistent across converters.
"""

from __future__ import annotations

import os
import re
import string
import unicodedata
from pathlib import Path
from typing import Final

# C0 control chars except \n, \r, \t (U+0009 is kept; U+000A/U+000D are handled
# separately when keep_newlines is False) plus C1 control chars.
_CONTROL_RE = re.compile(r"[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f\u0080-\u009f]")
_FORMAT_CHARS_RE = re.compile(r"[\u200b-\u200f\u2028-\u202f\ufeff]")

# ASCII punctuation characters, per CommonMark's definition
ASCII_PUNCT = frozenset(string.punctuation)


def is_punct_or_space(ch: str) -> bool:
    """True if *ch* is whitespace or a Unicode punctuation character.

    Used to decide whether bordering characters could break CommonMark's
    delimiter *flanking* rules. When the wrapped text begins/ends with such a
    character and the marker is not bordered by whitespace/punctuation in the
    surrounding text, ``**``/``*`` may be dropped. A single space inserted
    *outside* the markers (the "add a space after punctuation" scheme) keeps
    the emphasis valid while leaving the punctuation *inside* the emphasis
    for fidelity.

    Shared by ``docx2md`` (which *adds* the protective space) and ``md2docx``
    (which *removes* it again), so both sides agree on the exact predicate.
    """
    if ch.isspace():
        return True
    if ch in ASCII_PUNCT:
        return True
    return unicodedata.category(ch).startswith("P")


def clean_text(
    text: str, *, keep_newlines: bool = False, strip: bool = True
) -> str:
    """Remove invisible / control characters and normalise whitespace.

    Word exposes soft line breaks and cell wraps as literal ``\\n`` / ``\\r``
    characters, which split a Markdown table row (or any block) across several
    physical lines. For those cases pass ``keep_newlines=False`` so newlines
    collapse to spaces (the ``docx2md`` behaviour). PowerPoint manual line
    breaks should be preserved, so ``pptx2md`` passes ``keep_newlines=True``.

    Both modes:
    - ``U+000B`` (vertical tab), ``U+000C`` (form feed), ``U+00A0``
      (non-breaking space) → regular space
    - C0 / C1 control chars and Unicode format chars → stripped
    - leading/trailing whitespace trimmed

    Pass ``strip=False`` to keep the leading/trailing whitespace. Inline runs
    need this: the whitespace at a run boundary is real document content
    (e.g. the space in ``Hello **world**``), so it must survive the
    per-run cleaning and only be trimmed once at the paragraph level.
    """
    if not text:
        return ""
    text = text.replace("\u000b", " ").replace("\u000c", " ").replace("\u00a0", " ")

    if not keep_newlines:
        # Collapse Word line breaks / cell soft wraps to spaces so they never
        # break a Markdown table row onto multiple physical lines.
        text = text.replace("\r\n", " ").replace("\r", " ").replace("\n", " ")

    text = _CONTROL_RE.sub("", text)
    text = _FORMAT_CHARS_RE.sub("", text)
    # keep_newlines=True preserves \n/\r and only collapses runs of spaces/tabs;
    # otherwise collapse runs of spaces.
    text = re.sub(r"[ \t]+" if keep_newlines else r"  +", " ", text)
    return text.strip() if strip else text


def rel_path(base: str | os.PathLike[str], target: str | os.PathLike[str]) -> str:
    """Return a POSIX-style relative path from *base* to *target*.

    Markdown image references require forward slashes, but ``os.path.relpath``
    on Windows emits backslashes. This normalises the result so image links
    work consistently across platforms.
    """
    return os.path.relpath(target, base).replace("\\", "/")


DEFAULT_ASSET_DIR_NAME = "img"

# Placeholder emitted by ``docx2md`` for a real Word TOC field. ``md2docx``
# recognises both the canonical form and the namespaced variant.
TOC_PLACEHOLDER: Final[str] = "<!-- TOC -->"

_TOC_PLACEHOLDER_RE: Final[re.Pattern[str]] = re.compile(
    r"^<!--\s*(?:mdcast:)?toc\s*-->$", re.IGNORECASE
)


def is_toc_placeholder(text: str) -> bool:
    """True when *text* is a supported TOC placeholder comment."""
    return bool(_TOC_PLACEHOLDER_RE.match(text.strip()))


def resolve_output_paths(
    input_path: str | os.PathLike[str],
    output_path: str | os.PathLike[str] | None,
    asset_dir: str | os.PathLike[str] | None = None,
) -> tuple[Path, Path]:
    """Resolve Markdown and image paths for the ``*2md`` converters.

    The default result layout is a folder named after the input file::

        <input_stem>/<input_stem>.md
        <input_stem>/img/

    ``output_path`` may be a folder (the Markdown file is named after the input
    stem) or an explicit ``.md`` file path for backwards compatibility.
    ``asset_dir`` may be absolute or relative to the Markdown file's folder; it
    defaults to ``img`` next to the Markdown file.
    """
    src = Path(input_path)
    stem = src.stem

    if output_path is None:
        md_path = src.parent / stem / f"{stem}.md"
    else:
        out = Path(output_path)
        md_path = out if out.suffix.lower() == ".md" else out / f"{stem}.md"

    if asset_dir is None:
        assets = md_path.parent / DEFAULT_ASSET_DIR_NAME
    else:
        assets = Path(asset_dir)
        if not assets.is_absolute():
            assets = md_path.parent / assets

    return md_path, assets


def prepare_asset_dir(asset_dir: Path) -> None:
    """Prepare *asset_dir* for a deterministic re-run.

    Removes existing files (but leaves the directory in place) and ensures the
    directory exists. Both converters clear only files, never nested
    subdirectories, so this matches their prior behaviour.
    """
    if asset_dir.exists():
        for f in asset_dir.iterdir():
            if f.is_file():
                f.unlink()
    else:
        asset_dir.mkdir(parents=True, exist_ok=True)
