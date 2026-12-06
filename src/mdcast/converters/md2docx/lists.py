"""Shared helpers for real Word list numbering."""

from __future__ import annotations

from typing import Any, cast

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

_ORDERED_FORMATS: frozenset[str] = frozenset(
    {
        "decimal",
        "decimalZero",
        "upperLetter",
        "lowerLetter",
        "upperRoman",
        "lowerRoman",
        "ordinal",
        "cardinalText",
        "ordinalText",
    }
)

_PPR_SUCCESSORS: tuple[str, ...] = (
    "w:suppressLineNumbers",
    "w:pBdr",
    "w:shd",
    "w:tabs",
    "w:suppressAutoHyphens",
    "w:kinsoku",
    "w:wordWrap",
    "w:overflowPunct",
    "w:topLinePunct",
    "w:autoSpaceDE",
    "w:autoSpaceDN",
    "w:bidi",
    "w:adjustRightInd",
    "w:snapToGrid",
    "w:spacing",
    "w:ind",
    "w:contextualSpacing",
    "w:mirrorIndents",
    "w:suppressOverlap",
    "w:jc",
    "w:textDirection",
    "w:textAlignment",
    "w:textboxTightWrap",
    "w:outlineLvl",
    "w:divId",
    "w:cnfStyle",
    "w:rPr",
    "w:sectPr",
    "w:pPrChange",
)


def _numbering_root(doc: Any) -> Any:
    return doc.part.numbering_part.element


def find_list_style_id(doc: Any) -> str | None:
    """Return the style ID for ``List Paragraph`` if the document has one."""
    for style in doc.styles:
        name = (style.name or "").strip().casefold().replace(" ", "")
        if name in {"listparagraph", "list"}:
            return style.style_id
    return None


def _abstract_id_for_num(root: Any, num_id: int) -> int | None:
    for num in root.findall(qn("w:num")):
        raw = num.get(qn("w:numId"))
        if raw is None or not raw.isdigit() or int(raw) != num_id:
            continue
        abstract = num.find(qn("w:abstractNumId"))
        value = abstract.get(qn("w:val")) if abstract is not None else None
        if value is not None and value.isdigit():
            return int(value)
    return None


def _level_format(root: Any, abstract_id: int, level: int) -> str | None:
    for abstract in root.findall(qn("w:abstractNum")):
        raw = abstract.get(qn("w:abstractNumId"))
        if raw is None or not raw.isdigit() or int(raw) != abstract_id:
            continue
        for lvl in abstract.findall(qn("w:lvl")):
            ilvl = lvl.get(qn("w:ilvl"))
            if ilvl is None or not ilvl.isdigit() or int(ilvl) != level:
                continue
            fmt = lvl.find(qn("w:numFmt"))
            return fmt.get(qn("w:val")) if fmt is not None else None
    return None


def _is_ordered_format(fmt: str | None) -> bool:
    return fmt is not None and fmt.casefold() in _ORDERED_FORMATS


def find_num_id_in_document(doc: Any, *, ordered: bool, level: int = 0) -> int | None:
    """Find an existing bullet/decimal ``numId`` in the document."""
    root = _numbering_root(doc)
    candidates: list[int] = []
    for num in root.findall(qn("w:num")):
        raw = num.get(qn("w:numId"))
        if raw is None or not raw.isdigit():
            continue
        abstract = num.find(qn("w:abstractNumId"))
        abstract_raw = abstract.get(qn("w:val")) if abstract is not None else None
        if abstract_raw is None or not abstract_raw.isdigit():
            continue
        formats = [
            _level_format(root, int(abstract_raw), candidate_level)
            for candidate_level in (level, 0)
        ]
        matches = any(
            _is_ordered_format(fmt) if ordered else fmt == "bullet"
            for fmt in formats
        )
        if matches:
            candidates.append(int(raw))
    return min(candidates) if candidates else None


def find_num_id_in_catalog(
    catalog: dict[str, dict[str, Any]] | None, *, ordered: bool, level: int = 0
) -> int | None:
    """Find a bullet/decimal ``numId`` in template metadata."""
    if not catalog:
        return None
    candidates: list[int] = []
    for key, info in catalog.items():
        if not key.isdigit():
            continue
        levels = cast("dict[str, str]", info.get("levels") or {})
        formats: list[str | None] = [
            levels.get(str(candidate_level))
            for candidate_level in (level, 0)
        ]
        matches = any(
            _is_ordered_format(fmt) if ordered else fmt == "bullet"
            for fmt in formats
        )
        if matches:
            candidates.append(int(key))
    return min(candidates) if candidates else None


def _new_abstract_num(root: Any, *, ordered: bool) -> int:
    abstract_ids = [
        int(raw)
        for abstract in root.findall(qn("w:abstractNum"))
        if (raw := abstract.get(qn("w:abstractNumId"))) is not None and raw.isdigit()
    ]
    abstract_id = max(abstract_ids, default=-1) + 1
    abstract = OxmlElement("w:abstractNum")
    _ = abstract.set(qn("w:abstractNumId"), str(abstract_id))

    for level in range(9):
        lvl = OxmlElement("w:lvl")
        _ = lvl.set(qn("w:ilvl"), str(level))

        start = OxmlElement("w:start")
        _ = start.set(qn("w:val"), "1")
        lvl.append(start)

        fmt = OxmlElement("w:numFmt")
        _ = fmt.set(qn("w:val"), "decimal" if ordered else "bullet")
        lvl.append(fmt)

        text = OxmlElement("w:lvlText")
        _ = text.set(qn("w:val"), f"%{level + 1}." if ordered else "•")
        lvl.append(text)

        justification = OxmlElement("w:lvlJc")
        _ = justification.set(qn("w:val"), "left")
        lvl.append(justification)

        if not ordered:
            run_properties = OxmlElement("w:rPr")
            fonts = OxmlElement("w:rFonts")
            _ = fonts.set(qn("w:ascii"), "Symbol")
            _ = fonts.set(qn("w:hAnsi"), "Symbol")
            run_properties.append(fonts)
            lvl.append(run_properties)

        abstract.append(lvl)

    root.insert(0, abstract)
    return abstract_id


def create_num_id(doc: Any, *, ordered: bool) -> int:
    """Create a new bullet/decimal numbering instance and return its numId."""
    root = _numbering_root(doc)
    abstract_id = _new_abstract_num(root, ordered=ordered)
    num = root.add_num(abstract_id)
    raw = num.get(qn("w:numId"))
    if raw is None or not raw.isdigit():
        raise RuntimeError("Failed to create Word numbering definition")
    return int(raw)


def get_or_create_num_id(
    doc: Any,
    catalog: dict[str, dict[str, Any]] | None,
    *,
    ordered: bool,
    level: int = 0,
) -> int:
    """Return a usable numId, preferring the template's own numbering."""
    num_id = find_num_id_in_catalog(catalog, ordered=ordered, level=level)
    if num_id is not None:
        return num_id
    num_id = find_num_id_in_document(doc, ordered=ordered, level=level)
    if num_id is not None:
        return num_id
    return create_num_id(doc, ordered=ordered)


def restart_numbering(doc: Any, num_id: int, start: int) -> int:
    """Create a numbering instance that starts an ordered list at *start*."""
    if start <= 1:
        return num_id
    root = _numbering_root(doc)
    abstract_id = _abstract_id_for_num(root, num_id)
    if abstract_id is None:
        return num_id
    num = root.add_num(abstract_id)
    override = num.add_lvlOverride(0)
    start_override = OxmlElement("w:startOverride")
    _ = start_override.set(qn("w:val"), str(start))
    override.append(start_override)
    raw = num.get(qn("w:numId"))
    if raw is None or not raw.isdigit():
        return num_id
    return int(raw)


def set_list_numbering(
    paragraph_element: Any,
    num_id: int,
    level: int,
    style_id: str | None = None,
) -> None:
    """Attach ``w:numPr`` to a paragraph element."""
    p_pr = paragraph_element.get_or_add_pPr()

    if style_id:
        style = p_pr.find(qn("w:pStyle"))
        if style is None:
            style = OxmlElement("w:pStyle")
            _ = p_pr.insert(0, style)
        _ = style.set(qn("w:val"), style_id)

    num_pr = p_pr.find(qn("w:numPr"))
    if num_pr is None:
        num_pr = OxmlElement("w:numPr")
        _ = p_pr.insert_element_before(num_pr, *_PPR_SUCCESSORS)

    ilvl = num_pr.find(qn("w:ilvl"))
    if ilvl is None:
        ilvl = OxmlElement("w:ilvl")
        _ = num_pr.insert(0, ilvl)
    _ = ilvl.set(qn("w:val"), str(level))

    num = num_pr.find(qn("w:numId"))
    if num is None:
        num = OxmlElement("w:numId")
        _ = num_pr.append(num)
    _ = num.set(qn("w:val"), str(num_id))
