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
content. A custom XML part stores the format prototypes collected from the
removed body.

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

## Limitations

- Format prototypes are cloned from the removed body. If the source body has no
  representative table, `md2docx` falls back to a grid-style table.
- Images whose Markdown filename contains `rIdN` reuse the template's original
  media and display size; other images are embedded from the referenced file.
- The fixed front matter in Markdown is ignored in template mode. Regenerate
  the template when front matter changes.
