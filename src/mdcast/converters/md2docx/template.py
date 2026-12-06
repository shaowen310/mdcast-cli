"""Template-based rendering for ``md2docx``.

This module renders the *replaceable* Markdown body into a DOCX template made
by ``mdcast docx2template``. The template's headings, paragraphs, images,
tables, section breaks, headers/footers and Word TOC field are preserved; only
the body between the template's insertion bookmarks is regenerated.
"""

from __future__ import annotations

import copy
import re
from dataclasses import dataclass
from pathlib import Path
from typing import TYPE_CHECKING, Any, Final, cast

from lxml import etree

from markdown_it import MarkdownIt
from markdown_it.token import Token

from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Emu
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from mdcast.converters.common import clean_text
from mdcast.converters.docx2template.converter import (
    BODY_END_NAME,
    BODY_START_NAME,
    TEMPLATE_NAMESPACE,
    TEMPLATE_VERSION,
    TemplateError,
)
from mdcast.converters.md2docx.converter import (
    CODE_FONT,
    _apply_indent,  # pyright: ignore[reportPrivateUsage]
    _BlockContext,  # pyright: ignore[reportPrivateUsage]
    _is_page_anchor,  # pyright: ignore[reportPrivateUsage]
    _is_toc_placeholder_token,  # pyright: ignore[reportPrivateUsage]
    _last_content_index,  # pyright: ignore[reportPrivateUsage]
    _render_inline,  # pyright: ignore[reportPrivateUsage]
    _set_bottom_border,  # pyright: ignore[reportPrivateUsage]
    _set_update_fields,  # pyright: ignore[reportPrivateUsage]
)
from mdcast.converters.md2docx.lists import (
    find_list_style_id,
    get_or_create_num_id,
    restart_numbering,
    set_list_numbering,
)

if TYPE_CHECKING:
    from docx.oxml.text.run import CT_R

_VOLATILE_TAGS: Final[frozenset[str]] = frozenset(
    {
        qn("w:bookmarkStart"),
        qn("w:bookmarkEnd"),
        qn("w:proofErr"),
        qn("w:lastRenderedPageBreak"),
        qn("w:commentRangeStart"),
        qn("w:commentRangeEnd"),
        qn("w:fldChar"),
        qn("w:instrText"),
    }
)

_RPR_ORDER: Final[tuple[str, ...]] = (
    "rStyle",
    "rFonts",
    "b",
    "bCs",
    "i",
    "iCs",
    "caps",
    "smallCaps",
    "strike",
    "dstrike",
    "outline",
    "shadow",
    "emboss",
    "imprint",
    "noProof",
    "snapToGrid",
    "vanish",
    "webHidden",
    "color",
    "spacing",
    "w",
    "kern",
    "position",
    "sz",
    "szCs",
    "highlight",
    "u",
    "effect",
    "bdr",
    "shd",
    "fitText",
    "vertAlign",
    "rtl",
    "cs",
    "em",
    "lang",
    "eastAsianLayout",
    "specVanish",
    "oMath",
)

_RENDERED_INLINE_TYPES: Final[frozenset[str]] = frozenset(
    {"text", "code_inline", "image", "softbreak", "hardbreak"}
)


@dataclass
class TemplateData:
    """Parsed template document and its format catalog."""

    path: Path
    document: Any
    styles: dict[str, str]
    prototypes: dict[str, Any]
    images: dict[str, dict[str, str]]
    numbering: dict[str, dict[str, Any]]
    content_start: str
    toc_instruction: str
    start_marker: Any
    end_marker: Any


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _normalise(text: str) -> str:
    return clean_text(text).casefold()


def _load_metadata(
    path: Path,
) -> tuple[
    Any,
    dict[str, str],
    dict[str, Any],
    dict[str, dict[str, str]],
    dict[str, dict[str, Any]],
    str,
    str,
]:
    from zipfile import ZipFile

    with ZipFile(path) as archive:
        candidates = [
            name
            for name in archive.namelist()
            if name.startswith("customXml/") and name.endswith(".xml")
        ]
        metadata_root: Any = None
        for name in candidates:
            blob = archive.read(name)
            if b"mdcastTemplate" not in blob:
                continue
            root = etree.fromstring(blob)
            if root.tag == f"{{{TEMPLATE_NAMESPACE}}}mdcastTemplate":
                metadata_root = root
                break
    if metadata_root is None:
        raise TemplateError(f"Not an mdcast template: {path}")

    version = metadata_root.findtext(f"{{{TEMPLATE_NAMESPACE}}}version") or ""
    if version != str(TEMPLATE_VERSION):
        raise TemplateError(
            f"Unsupported template version {version!r}; expected {TEMPLATE_VERSION}"
        )

    def child_text(tag: str) -> str:
        return metadata_root.findtext(f"{{{TEMPLATE_NAMESPACE}}}{tag}") or ""

    styles: dict[str, str] = {}
    for style in metadata_root.iter(f"{{{TEMPLATE_NAMESPACE}}}style"):
        key = style.get("key")
        value = style.get("id")
        if key and value:
            styles[key] = value

    numbering: dict[str, dict[str, Any]] = {}
    numbering_el = metadata_root.find(f"{{{TEMPLATE_NAMESPACE}}}numbering")
    if numbering_el is not None:
        for num in numbering_el.iter(f"{{{TEMPLATE_NAMESPACE}}}num"):
            num_id = num.get("id")
            if not num_id:
                continue
            levels: dict[str, str] = {}
            for level in num.iter(f"{{{TEMPLATE_NAMESPACE}}}level"):
                ilvl = level.get("ilvl")
                fmt = level.get("numFmt")
                if ilvl and fmt:
                    levels[ilvl] = fmt
            numbering[num_id] = {
                "abstractId": num.get("abstractId") or "",
                "levels": levels,
            }

    images: dict[str, dict[str, str]] = {}
    for image in metadata_root.iter(f"{{{TEMPLATE_NAMESPACE}}}image"):
        rid = image.get("id")
        if rid:
            images[rid] = dict(image.attrib)

    prototypes: dict[str, Any] = {}
    for prototype in metadata_root.iter(f"{{{TEMPLATE_NAMESPACE}}}prototype"):
        key = prototype.get("key")
        xml = prototype.text or ""
        if key and xml:
            try:
                prototypes[key] = parse_xml(xml.encode("utf-8"))
            except etree.XMLSyntaxError as exc:
                raise TemplateError(
                    f"Invalid prototype {key!r} in template {path}"
                ) from exc

    return (
        metadata_root,
        styles,
        prototypes,
        images,
        numbering,
        child_text("contentStart"),
        child_text("tocInstruction"),
    )


def load_template(path: str | Path) -> TemplateData:
    """Open and validate an mdcast template DOCX."""
    template_path = Path(path)
    if not template_path.exists():
        raise FileNotFoundError(f"Template file not found: {template_path}")

    (
        _,
        styles,
        prototypes,
        images,
        numbering,
        content_start,
        toc_instruction,
    ) = _load_metadata(template_path)
    document = Document(str(template_path))
    body: Any = cast("Any", document.element).body

    start_marker: Any = None
    for element in body:
        if (
            element.tag == qn("w:bookmarkStart")
            and element.get(qn("w:name")) == BODY_START_NAME
        ):
            start_marker = element
            break
    if start_marker is None:
        raise TemplateError(f"Template has no {BODY_START_NAME} bookmark")

    bookmark_id = start_marker.get(qn("w:id"))
    end_marker: Any = None
    started = False
    for element in body:
        if element is start_marker:
            started = True
            continue
        if (
            started
            and element.tag == qn("w:bookmarkEnd")
            and element.get(qn("w:id")) == bookmark_id
        ):
            end_marker = element
            break
    if end_marker is None:
        raise TemplateError(f"Template has no matching {BODY_END_NAME} bookmark")

    return TemplateData(
        path=template_path,
        document=document,
        styles=styles,
        prototypes=prototypes,
        images=images,
        numbering=numbering,
        content_start=content_start,
        toc_instruction=toc_instruction,
        start_marker=start_marker,
        end_marker=end_marker,
    )


def _clear_insertion_region(template: TemplateData) -> None:
    body = template.document.element.body
    start = body.index(template.start_marker)
    end = body.index(template.end_marker)
    for element in list(body)[start + 1 : end]:
        body.remove(element)


def _insert(template: TemplateData, element: Any) -> None:
    template.end_marker.addprevious(element)


def _mark_toc_fields_dirty(template: TemplateData) -> int:
    """Mark preserved TOC fields for refresh and return the number marked.

    Template mode keeps the template's Word TOC field and its cached result.
    Marking the field dirty makes Word recalculate it on open, so the cached
    entries do not remain as stale fixed text.
    """
    needle = clean_text(template.toc_instruction).casefold()
    marked = 0
    body = template.document.element.body

    for paragraph in body.iter(qn("w:p")):
        instructions = [
            clean_text(node.text or "").casefold()
            for node in paragraph.iter(qn("w:instrText"))
        ]
        is_toc = any(
            "toc" in instruction and (not needle or needle in instruction)
            for instruction in instructions
        )
        if not is_toc:
            continue

        for node in paragraph.iter(qn("w:fldChar")):
            if node.get(qn("w:fldCharType")) != "begin":
                continue
            _ = node.set(qn("w:dirty"), "true")
            marked += 1
            break

    if marked:
        _set_update_fields(template.document)
    return marked


def _strip_volatile(element: Any) -> None:
    for tag in _VOLATILE_TAGS:
        for node in list(element.iter(tag)):
            parent = node.getparent()
            if parent is not None:
                parent.remove(node)
    for section in list(element.iter(qn("w:sectPr"))):
        parent = section.getparent()
        if parent is not None:
            parent.remove(section)


def _new_paragraph_element(template: TemplateData) -> Any:
    paragraph = OxmlElement("w:p")
    p_pr = OxmlElement("w:pPr")
    paragraph.append(p_pr)
    style_id = template.styles.get("normal")
    if style_id:
        style = OxmlElement("w:pStyle")
        style.set(qn("w:val"), style_id)
        p_pr.append(style)
    return paragraph


def _pick_prototype(template: TemplateData, key: str) -> Any:
    prototype = template.prototypes.get(key)
    if prototype is not None:
        return prototype
    match = re.fullmatch(r"heading([1-6])", key)
    if match:
        level = int(match.group(1))
        for fallback in range(level - 1, 0, -1):
            if f"heading{fallback}" in template.prototypes:
                return template.prototypes[f"heading{fallback}"]
    body = template.prototypes.get("body")
    return body if body is not None else _new_paragraph_element(template)


def _paragraph_for(template: TemplateData, key: str) -> tuple[Any, Any]:
    """Return a fresh paragraph element and its baseline run properties."""
    paragraph = copy.deepcopy(_pick_prototype(template, key))
    baseline: Any = None
    for run in paragraph.findall(qn("w:r")):
        r_pr = run.find(qn("w:rPr"))
        if r_pr is not None:
            baseline = copy.deepcopy(r_pr)
            break

    for child in list(paragraph):
        if child.tag != qn("w:pPr"):
            paragraph.remove(child)
    for section in list(paragraph.iter(qn("w:sectPr"))):
        parent = section.getparent()
        if parent is not None:
            parent.remove(section)

    p_pr = paragraph.find(qn("w:pPr"))
    if p_pr is None:
        p_pr = OxmlElement("w:pPr")
        paragraph.insert(0, p_pr)
    if p_pr.find(qn("w:pStyle")) is None:
        style_key = key if key.startswith("heading") else "normal"
        style_id = template.styles.get(style_key)
        if style_id:
            style = OxmlElement("w:pStyle")
            style.set(qn("w:val"), style_id)
            _ = p_pr.insert(0, style)
    return paragraph, baseline


def _paragraph(template: TemplateData, element: Any) -> Paragraph:
    return Paragraph(element, template.document._body)


def _merge_baseline_rPr(run: Run, baseline: Any) -> None:
    if baseline is None:
        return
    r_pr = run._r.get_or_add_rPr()  # pyright: ignore[reportPrivateUsage]
    for child in baseline:
        tag = child.tag
        if r_pr.find(tag) is not None:
            continue
        clone = copy.deepcopy(child)
        name = _local_name(tag)
        if name in _RPR_ORDER:
            index = _RPR_ORDER.index(name)
            later = ["w:" + item for item in _RPR_ORDER[index + 1 :]]
            _ = r_pr.insert_element_before(clone, *later)
        else:
            r_pr.append(clone)


def _render_inline_with_baseline(
    paragraph: Paragraph,
    children: list[Token] | None,
    baseline: Any,
    on_image: Any,
) -> None:
    _render_inline(paragraph, children, on_image=on_image)
    for r_element in paragraph._p.iter(qn("w:r")):  # pyright: ignore[reportPrivateUsage]
        run = Run(cast("CT_R", r_element), paragraph)
        _merge_baseline_rPr(run, baseline)


def _rid_from_src(src: str | None) -> str | None:
    if not src:
        return None
    match = re.search(r"(rId\d+)", Path(src).name)
    return match.group(1) if match else None


def _resolve_asset(src: str, md_dir: Path) -> Path:
    path = Path(src)
    return path if path.is_absolute() else md_dir / path


def _drawing_from_prototype(template: TemplateData, key: str) -> Any:
    prototype = template.prototypes.get(key)
    if prototype is None:
        return None
    for tag in (qn("w:drawing"), qn("w:pict")):
        node = prototype.find(".//" + tag)
        if node is not None:
            return copy.deepcopy(node)
    return None


def _make_image_callback(
    template: TemplateData, md_dir: Path
) -> Any:
    def add_image(paragraph: Paragraph, token: Token, container: Any) -> None:
        rid = _rid_from_src(str(token.attrs.get("src") or ""))
        drawing: Any = None
        if rid and rid in template.images:
            drawing = _drawing_from_prototype(template, f"image:{rid}")
            if drawing is None:
                drawing = _drawing_from_prototype(template, "image")
        if drawing is not None:
            run = paragraph.add_run()
            if container is not None:
                container.append(run._r)  # pyright: ignore[reportPrivateUsage]
            run._r.append(drawing)  # pyright: ignore[reportPrivateUsage]
            return

        src = str(token.attrs.get("src") or "")
        if not src:
            return
        path = _resolve_asset(src, md_dir)
        if not path.exists():
            raise FileNotFoundError(f"Image referenced by Markdown not found: {path}")
        run = paragraph.add_run()
        if container is not None:
            container.append(run._r)  # pyright: ignore[reportPrivateUsage]
        _ = run.add_picture(str(path))

    return add_image


def _render_image_block(
    template: TemplateData, token: Token, md_dir: Path
) -> None:
    rid = _rid_from_src(str(token.attrs.get("src") or ""))
    key = f"image:{rid}" if rid and rid in template.images else "image"
    prototype = template.prototypes.get(key)
    if prototype is not None:
        element = copy.deepcopy(prototype)
        _strip_volatile(element)
        _insert(template, element)
        return

    element, _ = _paragraph_for(template, "body")
    paragraph = _paragraph(template, element)
    on_image = _make_image_callback(template, md_dir)
    on_image(paragraph, token, None)
    _insert(template, element)


def _is_single_image(inline: Token | None) -> Token | None:
    if inline is None or not inline.children:
        return None
    visible = [tok for tok in inline.children if tok.type in _RENDERED_INLINE_TYPES]
    if len(visible) == 1 and visible[0].type == "image":
        return visible[0]
    return None


def _render_heading(
    template: TemplateData,
    level: int,
    inline: Token | None,
    md_dir: Path,
) -> None:
    key = f"heading{min(max(level, 1), 6)}"
    element, baseline = _paragraph_for(template, key)
    paragraph = _paragraph(template, element)
    _render_inline_with_baseline(
        paragraph,
        inline.children if inline is not None else None,
        baseline,
        _make_image_callback(template, md_dir),
    )
    _insert(template, element)


def _render_paragraph(
    template: TemplateData,
    inline: Token | None,
    md_dir: Path,
    ctx: _BlockContext,
) -> None:
    key = "body"
    if ctx.list_stack:
        entry = ctx.list_stack[-1]
        kind = "ordered" if entry["ordered"] else "bullet"
        level = len(ctx.list_stack) - 1
        for candidate in (f"list:{kind}:{level}", f"list:{kind}"):
            if candidate in template.prototypes:
                key = candidate
                break

    element, baseline = _paragraph_for(template, key)
    paragraph = _paragraph(template, element)
    if ctx.list_stack:
        entry = ctx.list_stack[-1]
        set_list_numbering(
            element,
            int(entry["num_id"]),
            len(ctx.list_stack) - 1,
            template.styles.get("list") or find_list_style_id(template.document),
        )
    else:
        _apply_indent(paragraph, ctx)
    _render_inline_with_baseline(
        paragraph,
        inline.children if inline is not None else None,
        baseline,
        _make_image_callback(template, md_dir),
    )
    _insert(template, element)


def _render_code_block(template: TemplateData, token: Token) -> None:
    element, baseline = _paragraph_for(template, "body")
    paragraph = _paragraph(template, element)
    lines = token.content.split("\n")
    if lines and lines[-1] == "":
        _ = lines.pop()
    for index, line in enumerate(lines):
        run = paragraph.add_run(line)
        run.font.name = CODE_FONT
        _merge_baseline_rPr(run, baseline)
        if index < len(lines) - 1:
            _ = run.add_break()
    _insert(template, element)


def _render_rule(template: TemplateData) -> None:
    element, _ = _paragraph_for(template, "body")
    paragraph = _paragraph(template, element)
    _set_bottom_border(paragraph)
    _insert(template, element)


def _collect_table(tokens: list[Token], start: int) -> tuple[list[list[list[Token]]], int]:
    rows: list[list[list[Token]]] = []
    current: list[list[Token]] | None = None
    index = start + 1
    while index < len(tokens) and tokens[index].type != "table_close":
        token = tokens[index]
        if token.type == "tr_open":
            current = []
        elif token.type in ("th_open", "td_open"):
            inline = tokens[index + 1] if index + 1 < len(tokens) else None
            children = inline.children if inline is not None and inline.type == "inline" else []
            if current is not None:
                current.append(list(children or []))
            index += 1
        elif token.type == "tr_close" and current is not None:
            rows.append(current)
            current = None
        index += 1
    return rows, index + 1


def _render_table(
    template: TemplateData,
    rows: list[list[list[Token]]],
    md_dir: Path,
) -> None:
    if not rows:
        return
    columns = max(len(row) for row in rows)
    if columns == 0:
        return
    document = template.document
    table = document.add_table(rows=len(rows), cols=columns)
    table_element = table._element
    parent = table_element.getparent()
    if parent is not None:
        parent.remove(table_element)
    _insert(template, table_element)

    prototype = template.prototypes.get("table")
    if prototype is not None:
        proto_tbl_pr = prototype.find(qn("w:tblPr"))
        proto_style = (
            proto_tbl_pr.find(qn("w:tblStyle"))
            if proto_tbl_pr is not None
            else None
        )
        if proto_style is not None:
            dest_tbl_pr = table_element.find(qn("w:tblPr"))
            if dest_tbl_pr is not None:
                dest_style = dest_tbl_pr.find(qn("w:tblStyle"))
                if dest_style is None:
                    dest_style = OxmlElement("w:tblStyle")
                    _ = dest_tbl_pr.insert(0, dest_style)
                _ = dest_style.set(qn("w:val"), proto_style.get(qn("w:val")) or "")

        grid = prototype.find(qn("w:tblGrid"))
        grid_columns: list[Any] = (
            cast("list[Any]", grid.findall(qn("w:gridCol"))) if grid is not None else []
        )
        if len(grid_columns) == columns:
            for index, column in enumerate(table.columns):
                raw = str(grid_columns[index].get(qn("w:w")) or "")
                if not raw.isdigit():
                    continue
                width = Emu(int(raw) * 635)
                column.width = width
                for cell in column.cells:
                    cell.width = width
        else:
            section = document.sections[-1]
            total = section.page_width - section.left_margin - section.right_margin
            width = Emu(int(total / columns))
            for column in table.columns:
                column.width = width
                for cell in column.cells:
                    cell.width = width

    proto_cell_p = (
        prototype.find(".//" + qn("w:tc") + "/" + qn("w:p")) if prototype is not None else None
    )
    proto_p_pr = proto_cell_p.find(qn("w:pPr")) if proto_cell_p is not None else None

    on_image = _make_image_callback(template, md_dir)
    for row_index, row in enumerate(rows):
        for col_index, cell_tokens in enumerate(row):
            if col_index >= columns:
                break
            cell = table.cell(row_index, col_index)
            for extra in list(cell.paragraphs[1:]):
                _ = extra._p.getparent().remove(extra._p)
            paragraph = cell.paragraphs[0]
            element = paragraph._p
            for child in list(element):
                if child.tag != qn("w:pPr"):
                    element.remove(child)
            if proto_p_pr is not None:
                existing = element.find(qn("w:pPr"))
                if existing is not None:
                    element.remove(existing)
                element.insert(0, copy.deepcopy(proto_p_pr))
            _render_inline_with_baseline(paragraph, cell_tokens, None, on_image)


def _find_content_start(tokens: list[Token], content_start: str) -> int:
    if not content_start:
        return 0
    needle = _normalise(content_start)
    for index, token in enumerate(tokens):
        if token.type != "heading_open" or index + 1 >= len(tokens):
            continue
        inline = tokens[index + 1]
        if inline.type != "inline":
            continue
        text = "".join(
            child.content
            for child in (inline.children or [])
            if child.type in ("text", "code_inline")
        )
        normalised = _normalise(text)
        if normalised == needle or needle in normalised:
            return index
    raise TemplateError(
        f"Template content-start heading not found in Markdown: {content_start!r}"
    )


def render_blocks(
    template: TemplateData,
    tokens: list[Token],
    md_dir: Path,
) -> None:
    """Render Markdown tokens into the template's insertion region."""
    _clear_insertion_region(template)
    start = _find_content_start(tokens, template.content_start)
    ctx = _BlockContext()
    last_content = _last_content_index(tokens)
    index = start

    while index < len(tokens):
        token = tokens[index]
        token_type = token.type

        if token_type == "heading_open":
            inline = tokens[index + 1] if index + 1 < len(tokens) else None
            level = int(token.tag[1:]) if token.tag[1:].isdigit() else 1
            _render_heading(template, level, inline, md_dir)
            index += 3
            continue

        if token_type in ("paragraph_open", "inline"):
            inline = (
                tokens[index + 1]
                if token_type == "paragraph_open" and index + 1 < len(tokens)
                else token
            )
            image = _is_single_image(inline)
            if image is not None:
                _render_image_block(template, image, md_dir)
            else:
                _render_paragraph(template, inline, md_dir, ctx)
            index += 3 if token_type == "paragraph_open" else 1
            continue

        if token_type == "html_block":
            # Page anchors and TOC placeholders are layout markers supplied by
            # the template; they must not create duplicate content here.
            if not (_is_page_anchor(token) or _is_toc_placeholder_token(token)):
                _render_paragraph(template, None, md_dir, ctx)
            index += 1
            continue

        if token_type == "hr":
            if index < last_content:
                _render_rule(template)
            index += 1
            continue

        if token_type in ("fence", "code_block"):
            _render_code_block(template, token)
            index += 1
            continue

        if token_type == "blockquote_open":
            ctx.quote_depth += 1
            index += 1
            continue

        if token_type == "blockquote_close":
            ctx.quote_depth = max(0, ctx.quote_depth - 1)
            index += 1
            continue

        if token_type in ("bullet_list_open", "ordered_list_open"):
            ordered = token_type == "ordered_list_open"
            raw_start = (token.attrs or {}).get("start", "1") if ordered else "1"
            try:
                start = int(raw_start)
            except (TypeError, ValueError):
                start = 1
            level = len(ctx.list_stack)
            num_id = get_or_create_num_id(
                template.document, template.numbering, ordered=ordered, level=level
            )
            if ordered:
                num_id = restart_numbering(template.document, num_id, start)
            ctx.list_stack.append(
                {
                    "ordered": ordered,
                    "counter": start - 1,
                    "num_id": num_id,
                    "start": start,
                }
            )
            index += 1
            continue

        if token_type in ("bullet_list_close", "ordered_list_close"):
            if ctx.list_stack:
                _ = ctx.list_stack.pop()
            index += 1
            continue

        if token_type == "list_item_open":
            if ctx.list_stack:
                ctx.list_stack[-1]["counter"] += 1
            index += 1
            continue

        if token_type == "table_open":
            rows, next_index = _collect_table(tokens, index)
            _render_table(template, rows, md_dir)
            index = next_index
            continue

        index += 1


def convert_with_template(
    md_path: Path,
    docx_path: Path,
    template_path: Path,
) -> Path:
    """Convert *md_path* into *docx_path* using *template_path*."""
    text = md_path.read_text(encoding="utf-8-sig")
    template = load_template(template_path)
    parser = MarkdownIt("commonmark").enable("table")
    render_blocks(template, parser.parse(text), md_path.parent)
    _ = _mark_toc_fields_dirty(template)
    docx_path.parent.mkdir(parents=True, exist_ok=True)
    template.document.save(str(docx_path))
    return docx_path
