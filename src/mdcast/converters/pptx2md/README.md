# pptx2md

Convert PowerPoint `.pptx` files to Markdown with images extracted into an
`img/` folder. Preserves original text, group-shape hierarchy, reading
order, **tables** and **swimlane diagrams**. Output is faithful — no AI
rewriting — making it suitable as a preprocessing step for knowledge-base
ingestion.

## When to use

- Turn a `.pptx` into `.md` + images for editing, search, archiving, or restyling
- Preprocessing for knowledge-base / RAG ingestion (deterministic structure — see *Output specification* below)

Do **not** use for: translating slides (use `pptx-translate`), modifying the
original `.pptx`, or converting `.pdf` / `.key` files.

## Quick start

### As a library

```python
from mdcast.converters.pptx2md import convert

md_path, by_page = convert('input.pptx')
# → input/input.md + input/img/
# by_page == {1: ['page-01-img-01.png', ...], 2: [...], ...}
```

- The output folder is optional; defaults to `<input_stem>/` next to the source, with `<input_stem>.md` inside
- An explicit `.md` file path is still accepted as the second argument
- Extracted images go to `<result_dir>/img/`; old contents are removed first
- Returns a `(md_path, {page: [filename, ...]})` tuple for downstream tools

### As a CLI

```bash
# via the mdcast command
mdcast pptx2md <input.pptx> [output_dir] [--asset-dir <dir>]
```

## How it works

### 1. Item extraction

The converter walks `Presentation.slides`, recursively descends into GROUP
shapes, and collects four kinds of items:

| Item type | What happens |
|-----------|-------------|
| **Picture** | Extracted to `img/page-XX-img-YY.ext` (after master/background filtering) |
| **Text frame** | Paragraph text concatenated, kept as one block per shape |
| **Table** | Cell text extracted row-by-row, rendered as a GFM Markdown table |
| **Connector / diagram** | LINE shapes signal a diagram slide (see *Diagram handling* below) |

### 2. Diagram handling

Slides with LINE/connector shapes are detected automatically and rendered as
a cropped PNG image via LibreOffice (best quality). Two refinements keep the
output faithful to what users actually see in PowerPoint:

1. **Diagram-region cropping.** The flowchart's bounding box is computed from
   the LINE connectors and the `AUTO_SHAPE` nodes they actually touch
   (recursing through GROUPs). Standalone caption / container boxes on the
   side of a split slide are deliberately excluded. The rendered full-slide
   PNG is then cropped to that box, so descriptive copy that lives *outside*
   the diagram is **not** duplicated inside the image.
2. **Split-slide text extraction.** On split slides the left-hand
   explanatory column is pulled out and emitted as **plain paragraphs
   FIRST**, then the cropped **rendered image** of the flowchart is appended.
   This keeps the descriptive copy readable in plain-text / RAG pipelines
   while the diagram itself is preserved as a picture (its node text is not
   parsed, as that proved unreliable). A slide is treated as split when
   some non-title text sits clearly to the **left** of or **above** the
   diagram bbox (beyond a clearance margin). This includes full-width text
   placeholders above a small flowchart, which have no left-side gap. A slide
   whose entire body *is* the flowchart is emitted as the cropped image alone.

LibreOffice is auto-detected in PATH, `LIBREOFFICE_PATH` env var, or common
install locations.

Additional rules:

- **Vector-SmartArt pages are also rendered.** Pages with no `LINE` shapes
  but ≥ `SHAPE_DIAGRAM_THRESHOLD` (= 15) `AUTO_SHAPE` descendants are
  treated as diagrams. This catches SmartArt / native PowerPoint shapes
  that were never converted to `PICTURE` and have no connectors.
- **Fallback when no renderer is available.** If LibreOffice is missing or
  fails to produce an image for a particular diagram slide, the page is
  emitted as structured swimlane text instead. Lanes are taken from the
  slide's `GROUP` shapes — the first text inside each GROUP is its lane
  name, and text items on the slide are assigned to the lane whose `top`
  is the last one `≤` the item's `top` (so they read in visual order
  within each lane). Items above the topmost lane form a synthetic role
  bar at the start. Each lane renders as a `### <name>` subsection with
  its items joined by `→` arrows. If the slide has no `GROUP`-shaped
  lanes at all, the helper returns an empty result and the page is
  emitted as plain text via the generic path (no `→` arrows).

### 3. Brand / master image exclusion

Background and decorative images are excluded so `img/` stays focused on
real slide content. An image is dropped when **any** of these triggers:

| # | Heuristic | When it triggers | Typical case |
|---|-----------|------------------|--------------|
| 1 | **Full-bleed background** | `top ≈ 0`, `left ≈ 0`, `right ≥ 0.95 × slide_w`, `bottom ≥ 0.95 × slide_h` | Slide-master background covering the whole canvas |
| 2 | **Majority-recurring** | Identical image bytes (sha256) on `≥ max(2, ceil(0.5 × total_slides))` pages | Background image copied onto every slide |
| 3 | **Small corner brand** | Area `< 2%` of slide **and** width/height `< 20%` **and** 2+ edges within 10% of slide edge | Corporate logo, footer mark (too sparse for rule 2) |

The brand-asset thresholds are module-level constants at the top of
`converter.py` (`BRAND_AREA_FRAC`, `BRAND_DIM_FRAC`, `BRAND_MARGIN_FRAC`).

### 3b. Decorative standalone-picture exclusion (by slide title)

Some content slides carry purely illustrative pictures (e.g. icon art on
*业务痛点* / *应用价值* pages) whose information is already fully captured
by the extracted text. For those slides the standalone pictures are dropped
so the KB/RAG output stays text-only without losing signal.

Targeted, low-risk rule: a non-diagram slide's standalone pictures are
skipped only when its `##` title **contains** a keyword. The keyword list
is **not hard-coded** — it lives in `references/decorative_keywords.txt`
(one keyword per line, `#` comments and blank lines ignored; missing file →
no exclusions). It never touches the rendered flowchart image, never
touches body paragraphs, and only affects the specific pages whose title
matches. Edit that text file to enable/disable per deck. Programmatic
callers may pass `convert(..., decorative_keywords=[...])` or
`convert(..., decorative_keywords="path/to/file.txt")` to override per run.

### 4. Text cleaning

PowerPoint text frequently contains invisible control characters (e.g. `U+000B` vertical
tab for manual line breaks within a paragraph, `U+00A0` non-breaking space, or Unicode
format characters) that are not visible in PowerPoint but render as garbled boxes or
symbols in markdown output. All extracted text — body paragraphs, table cells, and slide
titles — passes through `_clean_text()` which:

| Character(s) | Treatment |
|---|---|
| `U+000B` (vertical tab / manual line break) | Replaced with space |
| `U+000C` (form feed) | Replaced with space |
| `U+00A0` (non-breaking space) | Replaced with space |
| C0 control set except `\n\r\t` | Stripped |
| C1 control set (`U+0080–U+009F`) | Stripped |
| Unicode format chars (`U+200B–U+200F`, `U+2028–U+202F`, `U+FEFF`) | Stripped |
| Multiple consecutive spaces | Collapsed to one |

This ensures the markdown output is clean, readable, and safe for downstream
knowledge-base ingestion without manual cleanup.

### 5. Reading order & headings

After collection, items are **sorted by (top, left)** to reconstruct
top-to-bottom, left-to-right reading order. The first short text per slide
(`len < 60`, no newline) becomes a `##` heading. Image references use
**relative paths** so the markdown is portable.

### Why not markitdown[pptx]?

`markitdown` writes image references like `![alt](img28.jpg)` but **does
not** extract the image binary — the reference name (Chinese) does not match
the actual file inside the zip. All links are broken. `python-pptx` walking
the shape tree directly is the only reliable approach.

## Output layout

```
<input_stem>/                  # default result folder
├── <input_stem>.md            # one section per slide, separated by ---
│                                  # diagram slides include:
│                                  #   cropped rendered image
└── img/
    ├── page-01-img-01.png     # extracted pictures
    ├── page-01-img-02.jpg
    ├── slide-06.png            # cropped rendered diagram (if LibreOffice available)
    └── ...
```

## Output specification

The markdown produced by `pptx2md` is a **machine-readable, splittable, traceable** knowledge-base corpus. This section defines its deterministic structure so that an Agent can parse, chunk, and extract fields into a knowledge base directly, with no manual polishing required.

### 1. Output Contract

The whole file satisfies the following invariants; an Agent can perform deterministic parsing against them.

| Item | Rule | Example |
|------|------|---------|
| First line of file | `# <PPT file name>` (emitted by the script) | `# Quarterly Report` |
| Slide boundary | `<!-- Slide N -->` comment, **unique and monotonically increasing**, used as a chunk anchor | `<!-- Slide 3 -->` |
| Slide title | The first short text on the slide (< 60 characters, no line breaks) is rendered as `##` | `## Project Progress` |
| Body | The remaining text paragraphs, original line breaks preserved | Paragraph block |
| Image reference | Relative path, fixed name `img/page-XX-img-YY.<ext>` | `![Image](img/page-03-img-01.png)` |
| Flow diagram | Rendered as `img/slide-XX.png` plus a swimlane text version | See "Diagram handling" above |

> **Masters, backgrounds, and brand images are auto-excluded** (see the "Heuristic" table in *Brand / master image exclusion* above): `img/` and image references only contain real content images. The rules cover three categories of decorative image: full-bleed backgrounds, page-spanning copies of the same background, and corner-anchored small brand logos / header-footer marks. No further filtering is needed at KB ingestion time.

### 2. Chunking Strategy

The knowledge base should treat **a single slide as the smallest ingestion unit**:

1. **Splitting** — use the regex `<!--\s*Slide\s+(\d+)\s*-->` to slice out each slide block.
2. **Unit structure** — each chunk = `{ slide_no, title, body_text, images[] }`.
3. **Title** — take the first `## ` line inside the block as `title`; if none, `title` falls back to empty or the file-level title.
4. **Body** — the plain text remaining after stripping `<!-- Slide N -->` and the title line.
5. **Images** — extract every `!\[[^\]]*\]\((img/[^)]+)\)` into the `images` list (relative paths; concatenate with the `img/` folder at ingestion time).

```python
import re
text = open(md_path, encoding='utf-8').read()
blocks = re.split(r'<!--\s*Slide\s+(\d+)\s*-->', text)
# blocks[0] = file header; thereafter, every two blocks = (slide_no, content)
for i in range(1, len(blocks), 2):
    no, content = int(blocks[i]), blocks[i+1]
    title = re.search(r'^##\s+(.+)$', content, re.M)
    images = re.findall(r'!\[[^\]]*\]\((img/[^)]+)\)', content)
```

### 3. Suggested Fields and Metadata

When writing to the knowledge base, attach the following to each chunk:

| Field | Source |
|-------|--------|
| `source_file` | Original PPT file name (the `# ` line) |
| `slide_no` | The N in `<!-- Slide N -->` |
| `title` | The `## ` title line |
| `content` | Plain text of the body |
| `images` | List of relative paths |
| `has_diagram` | Whether the `slide-XX.png` render exists |
| `lang` | Source language; set explicitly per deck (e.g. `zh`, `en`) |

### 4. Image Handling

- Paths are always **relative** and case-sensitive: `page-03-img-01.png` ≠ `Page-03-img-01.png`.
- Move the `img/` directory together with the markdown at ingestion time so the relative references stay valid; otherwise the images break.
- Non-ASCII file names are allowed, but markdown references must **not** be URL-encoded.

### 5. Character Set and Encoding

- Output file is **UTF-8 (no BOM)**; agents should read with `encoding='utf-8'`.
- Source-language punctuation is preserved as-is. Do **not** auto-convert Chinese punctuation (`，。：；？""''`) to English equivalents — that loses the original meaning. Likewise, leave English punctuation in English decks untouched.

### 6. Do Not "Rewrite"

Extraction is not rewriting. The ingested corpus must be the **same content** the user sees against the PPT:

| Anti-pattern | Consequence |
|--------------|-------------|
| Adding emoji to titles | Distorts the original intent |
| Bolding every number | Loses fidelity |
| Merging adjacent paragraphs | Loses line breaks |
| Fixing typos | User can no longer cross-check with screenshots and original business description |
| Auto-numbering / auto-listing | Destroys the author's original structure |

If a "secondarily processed" version is needed, save it to a **new** file — do not overwrite the raw extraction.

### 7. Speaker Notes (Not Extracted)

`pptx2md` does **not** extract speaker notes. If they need to be ingested as well, do a second pass with `python-pptx` and attach the result as an independent `notes` field on the corresponding `slide_no`:

```python
from pptx import Presentation
prs = Presentation(pptx_path)
for i, slide in enumerate(prs.slides, 1):
    notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ''
    # write to chunk[i]['notes']
```

## Dependencies

```bash
pip install python-pptx Pillow
```

**Optional — diagram rendering:** Install [LibreOffice](https://www.libreoffice.org/).
Without it, diagram slides fall back to structured text output.

## Bundled resources

- `converter.py` — main converter (item extraction, brand filtering,
  table rendering, diagram detection + LibreOffice rendering / swimlane fallback)
- `references/decorative_keywords.txt` — title keywords whose standalone
  decorative pictures are dropped on non-diagram slides (edit per deck)
