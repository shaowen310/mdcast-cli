# md2docx

Convert Markdown files to Word `.docx` documents. The mapping is the **exact
inverse** of the [`docx2md`](../docx2md/README.md) output contract, so a
Markdown file produced by `docx2md` converts back into an equivalent Word
document — and the round trip is idempotent.

## When to use

- Turn a `.md` into a `.docx` for delivery to people who work in Word
- Re-hydrate a Markdown knowledge-base export into a Word document
- Produce a Word document from Markdown that was produced by `docx2md`

**Not yet supported**: real Word lists, tables and embedded images — those
constructs are *degraded to plain text*, never dropped.

## Quick start

### As a library

```python
from mdcast.converters.md2docx import convert

out_path = convert('input.md', 'output.docx')
```

- `output.docx` is optional; defaults to the source file's stem
- Returns the path of the written `.docx` file

### As a CLI

```bash
mdcast md2docx <input.md> [output.docx]
```

- Prints `{"docx_path": "..."}` JSON to stdout
- Prints the output path as status information to stderr

## How it works

### 1. Block mapping

| Markdown | Word output |
|----------|-------------|
| `#` … `######` | Paragraph with style `Heading 1` … `Heading 6` |
| Paragraph | Paragraph with style `Normal` |
| `<!-- Page N -->` | Page break before the following block |
| Fenced code block | Paragraph in `Courier New`, line breaks preserved |
| `---` (thematic break) | Paragraph with a bottom border |
| Block quote | Paragraph with a left indent |
| List item | Paragraph with a list marker prefix (`- ` / `1. `) and indent |
| Table / image | Degraded to plain text (content preserved) |

### 2. Inline mapping

| Markdown | Word output |
|----------|-------------|
| `**bold**` | Run with `bold` set |
| `*italic*` | Run with `italic` set |
| `***bold italic***` | Run with both `bold` and `italic` set |
| `` `code` `` | Run with the `Courier New` font |
| `[text](url)` | Real `w:hyperlink` element with an external relationship |
| Soft line break | Space |
| Hard line break | Line break |

**Inline code wins over bold/italic** — a run that is both code-styled and
bold is rendered as a code span, mirroring the branch order of `docx2md`'s
inline wrapper.

### 3. The flanking-space rule

CommonMark's delimiter *flanking* rules would drop `**`/`*` when the
emphasised text begins or ends with punctuation. To keep the emphasis valid,
`docx2md` puts a single space *outside* the markers:

```
Word:  （重要）  (bold)
md:    " **（重要）** "
```

Those spaces are an artefact of the Markdown rendering, not document content.
`md2docx` removes them again — otherwise every `md → docx → md` round trip
would accumulate another space. A whitespace-only run is removed only when it
directly precedes or follows an emphasis group whose first / last character is
punctuation or whitespace, which is exactly the inverse of `docx2md`'s
insertion condition.

### 4. Page anchors

`docx2md` emits a `<!-- Page N -->` anchor before every heading. `md2docx`
turns such an anchor into a page break before the following block, so the
page structure of the original document survives the conversion.

The **first** anchor is ignored: it marks the document title, which already
starts the first page — a break there would add a blank leading page.

A thematic break at the very **end** of the document is skipped, because
`docx2md` terminates every document with a `---` line (the document's section
properties) which is a marker, not a rule.

## Output contract

The generated `.docx` follows these rules, which mirror `docx2md`'s contract
in the opposite direction:

| Rule | Detail |
|------|--------|
| Headings | Word styles `Heading 1` … `Heading 6` (never `Title`), so `docx2md` maps them back to `#` … `######` |
| Inline code | The font name must be exactly `Courier New` — `docx2md` recognises code by that name |
| Hyperlinks | A `w:hyperlink` element with an *external* relationship, so the URL survives the round trip |
| Page breaks | `page_break_before` on the block following a `<!-- Page N -->` anchor |
| Whitespace | Runs keep their boundary whitespace; the paragraph is trimmed once at the end |
| No AI rewriting | The output is a faithful rendering of the Markdown — nothing is summarised or rephrased |

## Not yet supported

The following constructs are recognised but **degraded to plain text** — their
content is preserved, their formatting is not:

| Construct | Current behaviour |
|-----------|-------------------|
| Ordered / bullet lists | Paragraph with a `- ` / `1. ` prefix and indentation |
| GFM tables | Plain paragraph text (the table rule is not enabled in the parser) |
| Images | The alt text is kept as plain text |
| HTML blocks | Skipped (except `<!-- Page N -->` anchors) |

Planned for a later release: real Word list styles, `Table Grid` tables,
embedded images, and a dedicated code-block style.

## Dependencies

```bash
pip install mdcast-cli
```

- **Required**: `markdown-it-py`, `python-docx`

## Round-trip guarantee

`md2docx` → `docx2md` is **idempotent**: converting a Markdown document to
Word and back yields Markdown that, when converted again, produces an
identical Word document. This is verified by
`tests/test_roundtrip.py` in this package.
