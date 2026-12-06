"""Build a reusable DOCX format template from a source document.

The template is the formatting source of truth for ``md2docx``. This module
keeps every package part of the source document unchanged except for
``word/document.xml``: the replaceable main body is removed, two zero-width
bookmarks mark the insertion point, and a custom XML part stores the format
prototypes collected from the removed body.

The Word TOC field is deliberately left untouched. Word can regenerate it
after ``md2docx`` inserts new content into the template.
"""

from __future__ import annotations

import copy
import re
import uuid
from pathlib import Path
from typing import Any, Final, cast
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

from lxml import etree

from docx.oxml.ns import qn

from mdcast.converters.common import clean_text

TEMPLATE_NAMESPACE: Final[str] = "urn:mdcast:template:1"
TEMPLATE_VERSION: Final[int] = 1
BODY_START_NAME: Final[str] = "_mdcast_body_start"
BODY_END_NAME: Final[str] = "_mdcast_body_end"

_W: Final[str] = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_PKG_REL: Final[str] = "{http://schemas.openxmlformats.org/package/2006/relationships}"
_CT: Final[str] = "{http://schemas.openxmlformats.org/package/2006/content-types}"
_CUSTOM_PROPS: Final[str] = (
    "{http://schemas.openxmlformats.org/officeDocument/2006/custom-properties}"
)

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


class TemplateError(ValueError):
    """Raised when a source DOCX cannot be turned into a usable template."""


def _element_text(element: Any) -> str:
    return "".join(node.text or "" for node in element.iter(qn("w:t")))


def _normalise(text: str) -> str:
    return clean_text(text).casefold()


def _is_paragraph(element: Any) -> bool:
    return element.tag == qn("w:p")


def _is_table(element: Any) -> bool:
    return element.tag == qn("w:tbl")


def _has_section_properties(element: Any) -> bool:
    return element.find(".//" + qn("w:sectPr")) is not None


def _paragraph_style_id(element: Any) -> str | None:
    p_pr = element.find(qn("w:pPr"))
    if p_pr is None:
        return None
    style = p_pr.find(qn("w:pStyle"))
    if style is None:
        return None
    return style.get(qn("w:val"))


def _parse_styles(styles_root: Any) -> dict[str, dict[str, Any]]:
    """Map style IDs to name / outline level / default flag."""
    styles: dict[str, dict[str, Any]] = {}
    for style in styles_root.findall(qn("w:style")):
        style_id = style.get(qn("w:styleId"))
        if not style_id:
            continue
        name_el = style.find(qn("w:name"))
        name = name_el.get(qn("w:val")) if name_el is not None else ""
        p_pr = style.find(qn("w:pPr"))
        outline: int | None = None
        if p_pr is not None:
            outline_el = p_pr.find(qn("w:outlineLvl"))
            if outline_el is not None:
                raw = outline_el.get(qn("w:val"))
                if raw is not None and raw.isdigit():
                    outline = int(raw)
        styles[style_id] = {
            "name": name or "",
            "type": style.get(qn("w:type")) or "paragraph",
            "outline": outline,
            "default": style.get(qn("w:default")) in ("1", "true", "on"),
        }
    return styles


def _heading_level(element: Any, styles: dict[str, dict[str, Any]]) -> int:
    """Return the 1-based heading level, or 0 for a non-heading."""
    if not _is_paragraph(element):
        return 0

    style_id = _paragraph_style_id(element)
    style = styles.get(style_id or "", {})
    if style.get("type") not in (None, "paragraph"):
        return 0
    name = str(style.get("name") or "")
    match = re.match(r"(?:heading|标题)\s*(\d+)", name, re.IGNORECASE)
    if match:
        return min(int(match.group(1)), 6)
    if name.strip().casefold() in {"title", "subtitle"}:
        return 1 if name.strip().casefold() == "title" else 2

    p_pr = element.find(qn("w:pPr"))
    outline: int | None = style.get("outline")
    if p_pr is not None:
        direct = p_pr.find(qn("w:outlineLvl"))
        if direct is not None:
            raw = direct.get(qn("w:val"))
            if raw is not None and raw.isdigit():
                outline = int(raw)
    if outline is not None and 0 <= outline <= 8:
        return min(outline + 1, 6)
    return 0


def _paragraph_rids(element: Any) -> list[str]:
    rids: list[str] = []
    for blip in element.iter(qn("a:blip")):
        rid = blip.get(qn("r:embed")) or blip.get(qn("r:link"))
        if rid and rid not in rids:
            rids.append(rid)
    return rids


def _has_page_break(element: Any) -> bool:
    for br in element.iter(qn("w:br")):
        if br.get(qn("w:type")) == "page":
            return True
    return False


def _find_toc_range(body: Any) -> tuple[int, int, str] | None:
    """Locate the outer TOC field and return its body index range/instruction."""
    depth = 0
    start = -1
    instruction = ""
    is_toc = False

    for index, element in enumerate(body):
        for node in element.iter():
            if node.tag == qn("w:fldChar"):
                kind = node.get(qn("w:fldCharType"))
                if kind == "begin":
                    if depth == 0:
                        start = index
                        instruction = ""
                        is_toc = False
                    depth += 1
                elif kind == "end" and depth > 0:
                    if depth == 1 and is_toc:
                        return start, index, instruction.strip()
                    depth -= 1
                    if depth == 0:
                        start = -1
                        is_toc = False
            elif node.tag == qn("w:instrText") and depth == 1:
                text = node.text or ""
                if re.match(r"\s*TOC\b", text, re.IGNORECASE):
                    is_toc = True
                    instruction = text
    return None


def _find_content_start(
    body: Any,
    styles: dict[str, dict[str, Any]],
    content_start: str | None,
    toc_range: tuple[int, int, str] | None,
) -> int:
    """Return the index of the first replaceable body element."""
    toc_indices: set[int] = set()
    if toc_range:
        _ = toc_indices.update(range(toc_range[0], toc_range[1] + 1))

    if content_start:
        needle = _normalise(content_start)
        for index, element in enumerate(body):
            if index in toc_indices or not _is_paragraph(element):
                continue
            text = _normalise(_element_text(element))
            if text and (text == needle or needle in text):
                return index
        raise TemplateError(
            f"Content-start heading not found in source document: {content_start!r}"
        )

    begin = toc_range[1] + 1 if toc_range else 0
    for index in range(begin, len(body)):
        element = body[index]
        if not _is_paragraph(element) or not _element_text(element).strip():
            continue
        if _has_section_properties(element):
            continue
        if _heading_level(element, styles) > 0:
            return index
    raise TemplateError(
        "Could not locate the replaceable body automatically; pass --content-start"
    )


def _prototype_xml(element: Any) -> str:
    """Serialise a prototype with content-specific markup removed."""
    clone = copy.deepcopy(element)
    for tag in _VOLATILE_TAGS:
        for node in list(clone.iter(tag)):
            parent = node.getparent()
            if parent is not None:
                parent.remove(node)
    for sect in list(clone.iter(qn("w:sectPr"))):
        parent = sect.getparent()
        if parent is not None:
            parent.remove(sect)
    return etree.tostring(clone, encoding="unicode")


def _table_column_count(table: Any) -> int:
    count = 0
    for row in table.findall(qn("w:tr")):
        cells = len(row.findall(qn("w:tc")))
        if cells > count:
            count = cells
    return count


def _parse_numbering(numbering_root: Any) -> dict[str, dict[str, Any]]:
    """Map each ``w:num`` ID to its abstract definition and level formats."""
    abstract_levels: dict[str, dict[str, str]] = {}
    for abstract in numbering_root.findall(qn("w:abstractNum")):
        abstract_id = abstract.get(qn("w:abstractNumId"))
        if abstract_id is None:
            continue
        levels: dict[str, str] = {}
        for level in abstract.findall(qn("w:lvl")):
            ilvl = level.get(qn("w:ilvl"))
            fmt = level.find(qn("w:numFmt"))
            if ilvl is not None and fmt is not None:
                levels[ilvl] = fmt.get(qn("w:val")) or ""
        abstract_levels[abstract_id] = levels

    catalog: dict[str, dict[str, Any]] = {}
    for num in numbering_root.findall(qn("w:num")):
        num_id = num.get(qn("w:numId"))
        abstract = num.find(qn("w:abstractNumId"))
        abstract_id = abstract.get(qn("w:val")) if abstract is not None else None
        if num_id is None or abstract_id is None:
            continue
        catalog[num_id] = {
            "abstractId": abstract_id,
            "levels": abstract_levels.get(abstract_id, {}),
        }
    return catalog


def _list_kind(
    numbering: dict[str, dict[str, Any]], num_id: str | None, level: str
) -> str | None:
    if num_id is None:
        return None
    info = numbering.get(num_id)
    if info is None:
        return None
    levels = cast("dict[str, str]", info.get("levels") or {})
    fmt: str | None = levels.get(level)
    if fmt == "bullet":
        return "bullet"
    if fmt in {
        "decimal",
        "decimalZero",
        "upperLetter",
        "lowerLetter",
        "upperRoman",
        "lowerRoman",
        "ordinal",
        "cardinalText",
        "ordinalText",
    }:
        return "ordered"
    return None


def _catalog_prototypes(
    elements: list[Any],
    styles: dict[str, dict[str, Any]],
    numbering: dict[str, dict[str, Any]],
) -> dict[str, str]:
    prototypes: dict[str, str] = {}

    for element in elements:
        if _is_table(element):
            columns = _table_column_count(element)
            _ = prototypes.setdefault(f"table:{columns}", _prototype_xml(element))
            _ = prototypes.setdefault("table", _prototype_xml(element))
            continue
        if not _is_paragraph(element):
            continue

        text = _element_text(element).strip()
        rids = _paragraph_rids(element)
        level = _heading_level(element, styles)

        p_pr = element.find(qn("w:pPr"))
        num_pr = p_pr.find(qn("w:numPr")) if p_pr is not None else None
        if num_pr is not None and level == 0:
            num_el = num_pr.find(qn("w:numId"))
            ilvl_el = num_pr.find(qn("w:ilvl"))
            num_id = num_el.get(qn("w:val")) if num_el is not None else None
            ilvl = ilvl_el.get(qn("w:val")) if ilvl_el is not None else "0"
            kind = _list_kind(numbering, num_id, ilvl)
            if kind:
                _ = prototypes.setdefault(
                    f"list:{kind}:{ilvl}", _prototype_xml(element)
                )
                _ = prototypes.setdefault(f"list:{kind}", _prototype_xml(element))
                continue

        if level and text:
            _ = prototypes.setdefault(f"heading{level}", _prototype_xml(element))
        if rids:
            for rid in rids:
                _ = prototypes.setdefault(f"image:{rid}", _prototype_xml(element))
            _ = prototypes.setdefault("image", _prototype_xml(element))
        elif text and level == 0:
            _ = prototypes.setdefault("body", _prototype_xml(element))
        elif _has_page_break(element):
            _ = prototypes.setdefault("pagebreak", _prototype_xml(element))

    return prototypes


def _parse_relationships(rels_root: Any) -> dict[str, str]:
    relationships: dict[str, str] = {}
    for rel in rels_root.findall(f"{_PKG_REL}Relationship"):
        rid = rel.get("Id")
        if rid:
            relationships[rid] = rel.get("Target") or ""
    return relationships


def _catalog_images(
    elements: list[Any], relationships: dict[str, str]
) -> dict[str, dict[str, str]]:
    catalog: dict[str, dict[str, str]] = {}
    for element in elements:
        for blip in element.iter(qn("a:blip")):
            rid = blip.get(qn("r:embed")) or blip.get(qn("r:link"))
            if not rid:
                continue
            node: Any = blip
            extent: Any = None
            while node is not None:
                candidate = node.find(qn("wp:extent"))
                if candidate is not None:
                    extent = candidate
                    break
                node = node.getparent()
            info: dict[str, str] = {"target": relationships.get(rid, "")}
            if extent is not None:
                info["cx"] = extent.get("cx") or ""
                info["cy"] = extent.get("cy") or ""
            _ = catalog.setdefault(rid, info)
    return catalog


def _style_id_map(styles: dict[str, dict[str, Any]]) -> dict[str, str]:
    mapped: dict[str, str] = {}
    for style_id, info in styles.items():
        if info.get("type") not in (None, "paragraph"):
            continue
        name = str(info.get("name") or "")
        match = re.match(r"(?:heading|标题)\s*(\d+)", name, re.IGNORECASE)
        if match:
            mapped[f"heading{min(int(match.group(1)), 6)}"] = style_id
        if name.strip().casefold().replace(" ", "") in {"listparagraph", "list"}:
            _ = mapped.setdefault("list", style_id)
        if info.get("default") and not mapped.get("normal"):
            mapped["normal"] = style_id
    return mapped


def _max_bookmark_id(root: Any) -> int:
    maximum = 0
    for node in root.iter(qn("w:bookmarkStart")):
        raw = node.get(qn("w:id"))
        if raw is not None and raw.isdigit():
            maximum = max(maximum, int(raw))
    return maximum


def _remove_existing_markers(body: Any) -> None:
    for element in list(body):
        if element.tag not in (qn("w:bookmarkStart"), qn("w:bookmarkEnd")):
            continue
        name = element.get(qn("w:name"))
        if name in (BODY_START_NAME, BODY_END_NAME):
            body.remove(element)


def _make_bookmark(bookmark_id: int, name: str, *, start: bool) -> Any:
    tag = qn("w:bookmarkStart") if start else qn("w:bookmarkEnd")
    element = etree.Element(tag)
    element.set(qn("w:id"), str(bookmark_id))
    if start:
        element.set(qn("w:name"), name)
    return element


def _build_metadata(
    *,
    source_name: str,
    content_start: str | None,
    toc_instruction: str,
    styles: dict[str, str],
    prototypes: dict[str, str],
    images: dict[str, dict[str, str]],
    numbering: dict[str, dict[str, Any]],
) -> bytes:
    meta = etree.Element(
        f"{{{TEMPLATE_NAMESPACE}}}mdcastTemplate",
        nsmap=cast(Any, {None: TEMPLATE_NAMESPACE}),
    )

    def add_text(parent: Any, tag: str, value: str) -> None:
        child = etree.SubElement(parent, f"{{{TEMPLATE_NAMESPACE}}}{tag}")
        child.text = value

    add_text(meta, "version", str(TEMPLATE_VERSION))
    add_text(meta, "source", source_name)
    add_text(meta, "contentStart", content_start or "")
    add_text(meta, "tocInstruction", toc_instruction)

    styles_el = etree.SubElement(meta, f"{{{TEMPLATE_NAMESPACE}}}styles")
    for key, value in styles.items():
        style = etree.SubElement(styles_el, f"{{{TEMPLATE_NAMESPACE}}}style")
        style.set("key", key)
        style.set("id", value)

    numbering_el = etree.SubElement(meta, f"{{{TEMPLATE_NAMESPACE}}}numbering")
    for num_id, info in numbering.items():
        num = etree.SubElement(numbering_el, f"{{{TEMPLATE_NAMESPACE}}}num")
        num.set("id", num_id)
        num.set("abstractId", str(info.get("abstractId") or ""))
        levels_el = etree.SubElement(num, f"{{{TEMPLATE_NAMESPACE}}}levels")
        levels = cast("dict[str, str]", info.get("levels") or {})
        for ilvl, fmt in levels.items():
            level = etree.SubElement(levels_el, f"{{{TEMPLATE_NAMESPACE}}}level")
            level.set("ilvl", str(ilvl))
            level.set("numFmt", str(fmt))

    images_el = etree.SubElement(meta, f"{{{TEMPLATE_NAMESPACE}}}images")
    for rid, info in images.items():
        image = etree.SubElement(images_el, f"{{{TEMPLATE_NAMESPACE}}}image")
        image.set("id", rid)
        for key, value in info.items():
            image.set(key, value)

    prototypes_el = etree.SubElement(meta, f"{{{TEMPLATE_NAMESPACE}}}prototypes")
    for key, xml in prototypes.items():
        proto = etree.SubElement(prototypes_el, f"{{{TEMPLATE_NAMESPACE}}}prototype")
        proto.set("key", key)
        proto.text = etree.CDATA(xml)

    return etree.tostring(
        meta, xml_declaration=True, encoding="UTF-8", standalone=True
    )


def _add_metadata_part(
    parts: dict[str, bytes], metadata: bytes
) -> tuple[dict[str, bytes], set[str]]:
    """Add the customXml metadata part and its relationships."""
    numbers = [
        int(match.group(1))
        for name in parts
        if (match := re.fullmatch(r"customXml/item(\d+)\.xml", name))
    ]
    number = max(numbers, default=0) + 1
    item_name = f"customXml/item{number}.xml"
    props_name = f"customXml/itemProps{number}.xml"
    item_rels_name = f"customXml/_rels/item{number}.xml.rels"
    rels_name = "word/_rels/document.xml.rels"
    content_types_name = "[Content_Types].xml"

    rels = etree.fromstring(parts[rels_name])
    existing_ids = [
        int(match.group(1))
        for rel in rels.findall(f"{_PKG_REL}Relationship")
        if (rid := rel.get("Id"))
        and (match := re.fullmatch(r"rId(\d+)", rid))
    ]
    rid = f"rId{max(existing_ids, default=0) + 1}"
    relationship = etree.SubElement(rels, f"{_PKG_REL}Relationship")
    relationship.set("Id", rid)
    relationship.set(
        "Type",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml",
    )
    relationship.set("Target", f"../customXml/item{number}.xml")

    item_rels = etree.Element(
        f"{_PKG_REL}Relationships",
        nsmap=cast(Any, {None: _PKG_REL[1:-1]}),
    )
    item_rel = etree.SubElement(item_rels, f"{_PKG_REL}Relationship")
    item_rel.set("Id", "rId1")
    item_rel.set(
        "Type",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps",
    )
    item_rel.set("Target", f"itemProps{number}.xml")

    props = etree.Element(
        f"{_CUSTOM_PROPS}datastoreItem",
        nsmap={"ds": _CUSTOM_PROPS[1:-1]},
    )
    props.set(f"{_CUSTOM_PROPS}itemID", "{" + str(uuid.uuid4()).upper() + "}")

    content_types = etree.fromstring(parts[content_types_name])
    override = etree.SubElement(content_types, f"{_CT}Override")
    override.set("PartName", f"/{props_name}")
    override.set(
        "ContentType",
        "application/vnd.openxmlformats-officedocument.customXmlProperties+xml",
    )

    new_parts = {item_name, props_name, item_rels_name}
    parts[item_name] = metadata
    parts[props_name] = etree.tostring(
        props, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    parts[item_rels_name] = etree.tostring(
        item_rels, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    parts[rels_name] = etree.tostring(
        rels, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    parts[content_types_name] = etree.tostring(
        content_types, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    return parts, new_parts


def _write_docx(
    output_path: Path, infos: list[ZipInfo], parts: dict[str, bytes], new_parts: set[str]
) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(output_path, "w") as archive:
        for info in infos:
            archive.writestr(info, parts[info.filename])
        for name in sorted(new_parts):
            archive.writestr(name, parts[name], compress_type=ZIP_DEFLATED)


def convert(
    input_path: str | Path,
    output_path: str | Path | None = None,
    *,
    content_start: str | None = None,
) -> Path:
    """Convert a DOCX into a reusable format template.

    Args:
        input_path: Source ``.docx`` file.
        output_path: Template path. Defaults to ``<input_stem>.template.docx``.
        content_start: Heading text where the replaceable body begins. If
            omitted, the first heading after the TOC field is used.

    Returns:
        The path of the written template DOCX.
    """
    source = Path(input_path)
    if not source.exists():
        raise FileNotFoundError(f"Input file not found: {source}")

    template = (
        Path(output_path) if output_path else source.with_name(f"{source.stem}.template.docx")
    )

    with ZipFile(source) as archive:
        infos = archive.infolist()
        parts = {info.filename: archive.read(info.filename) for info in infos}

    document = etree.fromstring(parts["word/document.xml"])
    styles_root = etree.fromstring(parts["word/styles.xml"])
    rels_root = etree.fromstring(parts["word/_rels/document.xml.rels"])
    numbering_root = (
        etree.fromstring(parts["word/numbering.xml"])
        if "word/numbering.xml" in parts
        else None
    )
    body = document.find(qn("w:body"))
    if body is None:
        raise TemplateError("Source document has no w:body element")

    style_map = _parse_styles(styles_root)
    children = list(body)
    toc_range = _find_toc_range(children)
    start_index = _find_content_start(children, style_map, content_start, toc_range)

    section_indices = [
        index
        for index, element in enumerate(children)
        if element.tag == qn("w:sectPr")
    ]
    if not section_indices:
        raise TemplateError("Source document has no final sectPr")
    final_section_index = section_indices[-1]
    if start_index >= final_section_index:
        raise TemplateError("Replaceable body is empty or after the final section")

    numbering = _parse_numbering(numbering_root) if numbering_root is not None else {}
    replaceable = children[start_index:final_section_index]
    prototypes = _catalog_prototypes(replaceable, style_map, numbering)
    relationships = _parse_relationships(rels_root)
    images = _catalog_images(replaceable, relationships)

    for element in replaceable:
        body.remove(element)
    _remove_existing_markers(body)

    bookmark_id = _max_bookmark_id(document) + 1
    marker_start = _make_bookmark(bookmark_id, BODY_START_NAME, start=True)
    marker_end = _make_bookmark(bookmark_id, BODY_END_NAME, start=False)
    body.insert(start_index, marker_start)
    body.insert(start_index + 1, marker_end)

    parts["word/document.xml"] = etree.tostring(
        document, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    metadata = _build_metadata(
        source_name=source.name,
        content_start=_element_text(children[start_index]).strip() or content_start or "",
        toc_instruction=toc_range[2] if toc_range else "",
        styles=_style_id_map(style_map),
        prototypes=prototypes,
        images=images,
        numbering=numbering,
    )
    parts, new_parts = _add_metadata_part(parts, metadata)
    _write_docx(template, infos, parts, new_parts)
    return template
