"""
md2docx converter.

Convert a Markdown file to a Word (.docx) document.

Usage:
    from mdcast.converters.md2docx import convert
    convert('input.md', 'output.docx')

Behavior:
- Headings (``#`` … ``######``) map to the Word styles ``Heading 1`` …
  ``Heading 6``.
- Inline formatting maps symmetrically to ``docx2md``: bold → ``run.bold``,
  italic → ``run.italic``, inline code → the ``Courier New`` font, and
  hyperlinks → a real ``w:hyperlink`` element with an external relationship.
- A ``<!-- Page N -->`` anchor (as emitted by ``docx2md`` before every
  heading) turns into a page break before the following block.
- Bullet and ordered lists become real Word numbering paragraphs
  (``w:numPr``); template numbering definitions are reused when available.
- GFM tables and images are native Word objects in template mode. In
  no-template mode they degrade to plain text: table markup becomes paragraph
  text and images keep their alt text.

The mapping is the exact inverse of the ``docx2md`` output contract, so
``md2docx`` → ``docx2md`` is idempotent.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import TYPE_CHECKING, Any, Final

from markdown_it import MarkdownIt
from markdown_it.token import Token

from docx import Document
from docx.enum.text import WD_BREAK
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches

from mdcast.converters.common import is_punct_or_space, is_toc_placeholder
from mdcast.converters.md2docx.lists import (
    find_list_style_id,
    get_or_create_num_id,
    restart_numbering,
    set_list_numbering,
)

if TYPE_CHECKING:
    from docx.text.paragraph import Paragraph

# The font name ``docx2md`` recognises as inline code. Must stay in sync with
# ``docx2md.converter._run_style``, otherwise code spans stop round-tripping.
CODE_FONT: Final[str] = "Courier New"

# ``<!-- Page N -->`` anchors as emitted by ``docx2md``.
_PAGE_ANCHOR_RE: Final[re.Pattern[str]] = re.compile(
    r"^<!--\s*Page\s+\d+\s*-->$", re.IGNORECASE
)

# Indentation used for the degraded rendering of block quotes.
_QUOTE_INDENT_IN: Final[float] = 0.5

# URL schemes that must never become a clickable external relationship.
# ``javascript:`` / ``vbscript:`` execute code when the generated document is
# opened, and ``data:`` can smuggle inline content. Legitimate targets
# (http, https, mailto, ftp, relative paths, …) are unaffected.
_BLOCKED_URL_SCHEMES: Final[frozenset[str]] = frozenset(
    {"javascript", "vbscript", "data"}
)


@dataclass
class _BlockContext:
    """Mutable state carried while walking the block-level token stream."""

    quote_depth: int = 0
    # One entry per open list: ``ordered`` flag and the running item counter.
    list_stack: list[dict[str, Any]] = field(default_factory=list)
    # Set by a ``<!-- Page N -->`` anchor; consumed by the next block.
    pending_page_break: bool = False
    # True once at least one block has been written (used to skip the page
    # break of the very first anchor, which would otherwise create a blank
    # leading page).
    started: bool = False


def _build_parser() -> MarkdownIt:
    """Return the Markdown parser.

    The CommonMark preset is used as-is — no extra rules are enabled. That way
    constructs outside the supported set (GFM tables, footnotes, …) are parsed
    as ordinary paragraphs and therefore *degrade to plain text* instead of
    being silently dropped.
    """
    return MarkdownIt("commonmark")


# ---------------------------------------------------------------------------
# Inline rendering
# ---------------------------------------------------------------------------


def _first_content_char(tokens: list[Token]) -> str | None:
    """Return the first visible character of an inline token run."""
    for tok in tokens:
        if tok.type in ("text", "code_inline") and tok.content:
            return tok.content[0]
    return None


def _last_content_char(tokens: list[Token]) -> str | None:
    """Return the last visible character of an inline token run."""
    for tok in reversed(tokens):
        if tok.type in ("text", "code_inline") and tok.content:
            return tok.content[-1]
    return None


def _emphasis_match_indices(children: list[Token]) -> dict[int, int]:
    """Map each emphasis-open index to the index of its matching close token.

    Computed in a single pass with a stack, so the cost is linear in the
    number of inline tokens. Scanning forward from every open token instead
    would be quadratic, which shows up on paragraphs that contain many
    emphasised spans.
    """
    stack: list[int] = []
    matches: dict[int, int] = {}
    for idx, tok in enumerate(children):
        ttype = tok.type
        if ttype in ("strong_open", "em_open"):
            stack.append(idx)
        elif ttype in ("strong_close", "em_close") and stack:
            matches[stack.pop()] = idx
    return matches


def _strip_flanking_spaces(children: list[Token]) -> list[Token]:
    """Remove the protective spaces ``docx2md`` adds outside emphasis markers.

    ``docx2md`` surrounds an emphasised run with a single space *outside* the
    markers whenever the emphasised text itself begins or ends with a
    punctuation character — CommonMark's flanking rules would otherwise drop
    the emphasis. Those spaces are an artefact of the Markdown rendering, not
    document content, so they must be removed again here; otherwise every
    ``md → docx → md`` round trip would accumulate another space.

    A whitespace-only text run is removed only when it directly precedes or
    follows an emphasis group whose first / last character is punctuation or
    whitespace — exactly the inverse of ``docx2md``'s insertion condition.
    """
    drop: set[int] = set()
    total = len(children)
    matches = _emphasis_match_indices(children)

    for idx, tok in enumerate(children):
        if tok.type not in ("strong_open", "em_open"):
            continue

        close_idx = matches.get(idx, -1)
        if close_idx < 0:
            continue
        inner = children[idx + 1 : close_idx]

        # Whitespace directly before the group.
        if idx > 0:
            prev = children[idx - 1]
            if prev.type == "text" and prev.content and not prev.content.strip():
                first = _first_content_char(inner)
                if first is not None and is_punct_or_space(first):
                    drop.add(idx - 1)

        # Whitespace directly after the group.
        if close_idx + 1 < total:
            nxt = children[close_idx + 1]
            if nxt.type == "text" and nxt.content and not nxt.content.strip():
                last = _last_content_char(inner)
                if last is not None and is_punct_or_space(last):
                    drop.add(close_idx + 1)

    if not drop:
        return children
    return [tok for idx, tok in enumerate(children) if idx not in drop]


def _safe_href(raw: object) -> str:
    """Return *raw* as a usable link target, or ``""`` when it must not be linked.

    ``markdown-it`` types attribute values loosely (``str | int | float``), so
    the target is coerced to ``str`` here. Two kinds of target are rejected:

    - an **empty** target — it would create an external relationship pointing
      nowhere;
    - a **script-bearing scheme** (``javascript:``, ``vbscript:``, ``data:``) —
      it would execute code or smuggle inline content when the generated
      document is opened.

    Only the scheme is inspected: a colon inside a path or query string
    (e.g. ``notes/a:b``) is not a scheme separator.

    This is a *second* layer of defence. ``markdown-it``'s own ``validateLink``
    already rejects those schemes by default, but that behaviour is
    configurable — this guard holds even if the parser's policy is relaxed.
    """
    href = str(raw).strip()
    if not href:
        return ""
    scheme, sep, _ = href.partition(":")
    if sep and not any(ch in scheme for ch in "/?#"):
        if scheme.lower() in _BLOCKED_URL_SCHEMES:
            return ""
    return href


def _make_hyperlink(paragraph: Paragraph, url: str) -> Any:
    """Append a ``w:hyperlink`` element to *paragraph* and return it.

    ``python-docx`` has no public API for hyperlinks, so the OOXML element is
    built by hand. The external relationship is registered on the document
    part, which is what ``docx2md`` resolves when reading the link back.

    *url* must be a non-empty, vetted target — see ``_safe_href``.
    """
    part = paragraph.part
    r_id = part.relate_to(url, RT.HYPERLINK, is_external=True)
    # ``OxmlElement`` returns a ``BaseOxmlElement``, a type the checker only
    # knows partially; the explicit annotation keeps that out of the callers.
    hyperlink: Any = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    paragraph._p.append(hyperlink)  # pyright: ignore[reportPrivateUsage]
    return hyperlink


def _add_run(
    paragraph: Paragraph,
    text: str,
    *,
    bold: bool = False,
    italic: bool = False,
    code: bool = False,
    container: Any = None,
) -> Any:
    """Append a run to *paragraph* (or to *container* when inside a hyperlink).

    Inline code always wins over bold/italic, mirroring the branch order of
    ``docx2md``'s ``_wrap_inline`` — there, a code-styled run is rendered as a
    code span regardless of any other emphasis.
    """
    run = paragraph.add_run(text)
    if code:
        run.font.name = CODE_FONT
    else:
        if bold:
            run.bold = True
        if italic:
            run.italic = True
    if container is not None:
        # lxml's ``append`` moves the element out of its current parent.
        container.append(run._r)  # pyright: ignore[reportPrivateUsage]
    return run


def _render_inline(
    paragraph: Paragraph,
    children: list[Token] | None,
    *,
    on_image: Any = None,
) -> None:
    """Render the inline children of a block into *paragraph*.

    ``on_image`` lets the template renderer embed a real picture instead of
    degrading an image token to its alt text.
    """
    if not children:
        return

    # Emphasis is tracked with counters so that nesting (``***x***``) is
    # rendered as bold + italic rather than one or the other.
    bold_depth = 0
    italic_depth = 0
    hyperlink: Any = None

    for tok in _strip_flanking_spaces(children):
        ttype = tok.type

        if ttype == "strong_open":
            bold_depth += 1
        elif ttype == "strong_close":
            bold_depth = max(0, bold_depth - 1)
        elif ttype == "em_open":
            italic_depth += 1
        elif ttype == "em_close":
            italic_depth = max(0, italic_depth - 1)
        elif ttype == "link_open":
            href = _safe_href(tok.attrs.get("href", ""))
            # An unusable target renders as plain text rather than as a
            # hyperlink element pointing nowhere.
            hyperlink = _make_hyperlink(paragraph, href) if href else None
        elif ttype == "link_close":
            hyperlink = None
        elif ttype == "text":
            if not tok.content:
                continue
            _add_run(
                paragraph,
                tok.content,
                bold=bold_depth > 0,
                italic=italic_depth > 0,
                container=hyperlink,
            )
        elif ttype == "code_inline":
            # Code wins over bold/italic — see ``_add_run``.
            _add_run(paragraph, tok.content, code=True, container=hyperlink)
        elif ttype == "softbreak":
            # A soft line break inside a paragraph is a space, matching how
            # ``docx2md`` collapses Word line breaks.
            _add_run(paragraph, " ", container=hyperlink)
        elif ttype == "hardbreak":
            run = _add_run(paragraph, "", container=hyperlink)
            run.add_break(WD_BREAK.LINE)
        elif ttype == "image":
            if on_image is not None:
                on_image(paragraph, tok, hyperlink)
            else:
                # Legacy mode has no template media to reuse — keep the alt
                # text so no content is lost.
                _add_run(paragraph, tok.content, container=hyperlink)
        elif ttype == "html_inline":
            # Raw inline HTML has no Word equivalent — drop the tag but keep
            # any text that followed it.
            continue


# ---------------------------------------------------------------------------
# Block rendering
# ---------------------------------------------------------------------------


def _apply_indent(paragraph: Paragraph, ctx: _BlockContext) -> None:
    """Indent *paragraph* for block quotes; Word numbering owns list indents."""
    if ctx.quote_depth:
        paragraph.paragraph_format.left_indent = Inches(
            _QUOTE_INDENT_IN * ctx.quote_depth
        )


def _new_paragraph(doc: Any, ctx: _BlockContext) -> Paragraph:
    """Create a paragraph, applying indentation and any pending page break."""
    paragraph = doc.add_paragraph()
    _apply_indent(paragraph, ctx)
    if ctx.pending_page_break:
        paragraph.paragraph_format.page_break_before = True
        ctx.pending_page_break = False
    ctx.started = True
    return paragraph


def _render_heading(
    doc: Any, level: int, inline: Token | None, ctx: _BlockContext
) -> None:
    """Render a heading block using the matching Word heading style."""
    paragraph = _new_paragraph(doc, ctx)
    style_name = f"Heading {min(max(level, 1), 6)}"
    try:
        paragraph.style = style_name
    except KeyError:
        # The default template ships Heading 1…9; if a custom template lacks
        # the style, fall back to Normal rather than failing the conversion.
        pass
    if inline is not None:
        _render_inline(paragraph, inline.children)


def _render_paragraph(doc: Any, inline: Token | None, ctx: _BlockContext) -> None:
    """Render a paragraph block, using Word numbering for list items."""
    paragraph = _new_paragraph(doc, ctx)
    if ctx.list_stack:
        entry = ctx.list_stack[-1]
        set_list_numbering(
            paragraph._p,  # pyright: ignore[reportPrivateUsage]
            int(entry["num_id"]),
            len(ctx.list_stack) - 1,
            find_list_style_id(doc),
        )
    if inline is not None:
        _render_inline(paragraph, inline.children)


def _set_bottom_border(paragraph: Paragraph) -> None:
    """Give *paragraph* a horizontal rule (bottom border)."""
    p_pr = paragraph._p.get_or_add_pPr()  # pyright: ignore[reportPrivateUsage]
    borders: Any = OxmlElement("w:pBdr")
    bottom: Any = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "auto")
    borders.append(bottom)
    # ``w:pBdr`` must precede ``w:shd`` / ``w:tabs`` / ``w:spacing`` etc.
    # inside ``w:pPr``; insert_element_before keeps the schema order valid.
    _ = p_pr.insert_element_before(
        borders,
        "w:shd",
        "w:tabs",
        "w:spacing",
        "w:ind",
        "w:jc",
        "w:rPr",
        "w:sectPr",
    )


def _render_rule(doc: Any, ctx: _BlockContext) -> None:
    """Render a thematic break as a paragraph with a bottom border."""
    paragraph = _new_paragraph(doc, ctx)
    _set_bottom_border(paragraph)


def _render_code_block(doc: Any, tok: Token, ctx: _BlockContext) -> None:
    """Render a fenced / indented code block as a monospaced paragraph."""
    paragraph = _new_paragraph(doc, ctx)
    lines = tok.content.split("\n")
    if lines and lines[-1] == "":
        _ = lines.pop()
    for idx, line in enumerate(lines):
        run = paragraph.add_run(line)
        run.font.name = CODE_FONT
        if idx < len(lines) - 1:
            run.add_break(WD_BREAK.LINE)


def _is_page_anchor(tok: Token) -> bool:
    """True if *tok* is a ``<!-- Page N -->`` anchor comment."""
    return tok.type == "html_block" and bool(
        _PAGE_ANCHOR_RE.match(tok.content.strip())
    )


def _last_content_index(tokens: list[Token]) -> int:
    """Return the index of the last content-bearing block token.

    Used to detect a thematic break that sits at the very end of the
    document: ``docx2md`` emits a trailing ``---`` for the document's section
    properties, which must not become a visible rule.
    """
    for idx in range(len(tokens) - 1, -1, -1):
        if tokens[idx].type != "hr":
            return idx
    return -1


def _is_toc_placeholder_token(tok: Token) -> bool:
    """True if *tok* is a ``<!-- TOC -->`` placeholder comment."""
    return tok.type == "html_block" and is_toc_placeholder(tok.content.strip())


def _set_update_fields(doc: Any) -> None:
    """Ask Word to recalculate fields when the document is opened."""
    settings = doc.settings.element
    update = settings.find(qn("w:updateFields"))
    if update is None:
        update = OxmlElement("w:updateFields")
        settings.append(update)
    _ = update.set(qn("w:val"), "true")


def _render_toc_field(doc: Any, ctx: _BlockContext) -> None:
    """Insert a real, initially empty Word TOC field at a placeholder."""
    paragraph = _new_paragraph(doc, ctx)
    begin: Any = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    begin.set(qn("w:dirty"), "true")
    paragraph._p.append(begin)  # pyright: ignore[reportPrivateUsage]

    instruction: Any = OxmlElement("w:instrText")
    instruction.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instruction.text = ' TOC \\o "1-3" \\h \\u '
    paragraph._p.append(instruction)  # pyright: ignore[reportPrivateUsage]

    separate: Any = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    paragraph._p.append(separate)  # pyright: ignore[reportPrivateUsage]

    _ = paragraph.add_run("Table of Contents")

    end: Any = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    paragraph._p.append(end)  # pyright: ignore[reportPrivateUsage]


def _render_blocks(doc: Any, tokens: list[Token]) -> None:
    """Render the block-level token stream into *doc*."""
    ctx = _BlockContext()
    last_content = _last_content_index(tokens)
    total = len(tokens)
    idx = 0

    while idx < total:
        tok = tokens[idx]
        ttype = tok.type

        if ttype == "heading_open":
            inline = tokens[idx + 1] if idx + 1 < total else None
            level = int(tok.tag[1:]) if tok.tag[1:].isdigit() else 1
            _render_heading(doc, level, inline, ctx)
            idx += 3
            continue

        if ttype == "paragraph_open":
            inline = tokens[idx + 1] if idx + 1 < total else None
            _render_paragraph(doc, inline, ctx)
            idx += 3
            continue

        if ttype == "inline":
            # A tight list item may expose its content as a bare ``inline``
            # token instead of a paragraph.
            _render_paragraph(doc, tok, ctx)
            idx += 1
            continue

        if ttype == "html_block":
            if _is_page_anchor(tok):
                # The first anchor marks the document title, which already
                # starts the first page — a break there would add a blank
                # leading page.
                if ctx.started:
                    ctx.pending_page_break = True
            elif _is_toc_placeholder_token(tok):
                _render_toc_field(doc, ctx)
            idx += 1
            continue

        if ttype == "hr":
            if idx < last_content:
                _render_rule(doc, ctx)
            idx += 1
            continue

        if ttype in ("fence", "code_block"):
            _render_code_block(doc, tok, ctx)
            idx += 1
            continue

        if ttype == "blockquote_open":
            ctx.quote_depth += 1
            idx += 1
            continue

        if ttype == "blockquote_close":
            ctx.quote_depth = max(0, ctx.quote_depth - 1)
            idx += 1
            continue

        if ttype in ("bullet_list_open", "ordered_list_open"):
            ordered = ttype == "ordered_list_open"
            raw_start = (tok.attrs or {}).get("start", "1") if ordered else "1"
            try:
                start = int(raw_start)
            except (TypeError, ValueError):
                start = 1
            level = len(ctx.list_stack)
            num_id = get_or_create_num_id(doc, None, ordered=ordered, level=level)
            if ordered:
                num_id = restart_numbering(doc, num_id, start)
            ctx.list_stack.append(
                {
                    "ordered": ordered,
                    "counter": start - 1,
                    "num_id": num_id,
                    "start": start,
                }
            )
            idx += 1
            continue

        if ttype in ("bullet_list_close", "ordered_list_close"):
            if ctx.list_stack:
                _ = ctx.list_stack.pop()
            idx += 1
            continue

        if ttype == "list_item_open":
            if ctx.list_stack:
                ctx.list_stack[-1]["counter"] += 1
            idx += 1
            continue

        if ttype == "list_item_close":
            idx += 1
            continue

        # Any other block token (table parts, raw HTML, …) is skipped here;
        # its text content is preserved by the paragraph handling above.
        idx += 1


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------


def convert(
    input_path: str | Path,
    output_path: str | Path | None = None,
) -> Path:
    """Convert a Markdown file to a Word ``.docx`` document.

    Args:
        input_path: Path to the source ``.md`` file.
        output_path: Path for the output ``.docx`` file. If ``None``,
            defaults to ``<input_stem>.docx``.

    Returns:
        The path of the written ``.docx`` file.
    """
    md_path = Path(input_path)
    if not md_path.exists():
        raise FileNotFoundError(f"Input file not found: {md_path}")

    docx_path = Path(output_path) if output_path else md_path.with_suffix(".docx")

    # ``utf-8-sig`` tolerates a byte-order mark and behaves like ``utf-8``
    # otherwise.
    text = md_path.read_text(encoding="utf-8-sig")

    doc = Document()
    _render_blocks(doc, _build_parser().parse(text))
    if any(is_toc_placeholder(line.strip()) for line in text.splitlines()):
        _set_update_fields(doc)

    docx_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(docx_path))

    return docx_path
