# docx2template

Convert a Word `.docx` into a reusable format template for
[`md2docx`](../md2docx/README.md).

The template keeps the source document's formatting instead of recreating it:

- styles, numbering definitions, theme and fonts
- headers/footers, page numbering and section properties
- cover page, front matter and document information tables
- media files and their relationships
- the **Word TOC field**, left untouched so Word can regenerate it after opening

Only the replaceable main body is removed. Two zero-width bookmarks
(`_mdcast_body_start` / `_mdcast_body_end`) mark where `md2docx` inserts new
content. A custom XML part stores the collected style, image and numbering
metadata, plus the format prototypes collected from the removed body.

## Quick start

```bash
mdcast docx2template <input.docx> [template.docx] [--content-start <heading>]
```

- `template.docx` defaults to `<input_stem>.template.docx`
- `--content-start` selects the heading where the replaceable body begins
- Without `--content-start`, the first heading after the TOC field is used

Example:

```bash
mdcast docx2template manual.docx manual-template.docx \
  --content-start "User Account & Preferences"
```

Then render Markdown into it:

```bash
mdcast md2docx manual.md manual-generated.docx --template manual-template.docx
```

### Library call

```python
from mdcast.converters.docx2template import convert

template = convert(
    "manual.docx",
    "manual-template.docx",
    content_start="User Account & Preferences",
)
```

## TOC handling

The source TOC field is not rewritten, regenerated, flattened or reformatted.
Its XML is preserved in the template and in documents generated from that
template. Word updates the cached entries and page numbers when the user
refreshes the field.

`docx2md` emits `<!-- TOC -->` for such fields. `md2docx --template` ignores
that placeholder because the template already owns the real field.

## Lists and numbering

`docx2template` keeps `word/numbering.xml` and records each `numId`, its
`abstractNumId` and per-level number formats (bullet, decimal, etc.) in the
custom XML metadata. It also catalogs list paragraph prototypes by list kind
and nesting level. `md2docx --template` prefers those `numId`s and prototypes
for generated Markdown lists, so bullets, numbering and indents follow the
source document. If no suitable definition is present, it reuses a definition
from the document or creates default bullet/decimal numbering.

Ordered lists whose Markdown start value is greater than 1 use a separate
numbering instance with `w:startOverride`, leaving the source numbering
definitions unchanged.

## Limitations

- Format prototypes are cloned from the removed body. If the source body has no
  representative table, `md2docx` falls back to a grid-style table. If it has
  no representative list paragraph, list numbering still works but markers and
  indentation come from the available numbering definitions or generated
  defaults.
- Images whose Markdown filename contains `rIdN` reuse the template's original
  media and display size; other images are embedded from the referenced file.
- The fixed front matter in Markdown is ignored in template mode. Regenerate
  the template when front matter changes.
