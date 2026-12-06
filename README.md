# mdcast-cli

A CLI tool for converting between Markdown and Office document formats.

## Installation

```bash
pip install mdcast-cli

# Non-Windows platforms need vector-image conversion support
pip install "mdcast-cli[vector]"
```

Install from source (development mode):

```bash
git clone <repo-url>
cd mdcast-cli

pip install -e .

# Non-Windows platforms need vector-image conversion support
pip install -e ".[vector]"
```

> **Tip:** If the repository lives in a synced folder (OneDrive, Dropbox, …),
> create the virtual environment *outside* it and point your editor at it.
> A `.venv` inside the repo adds hundreds of megabytes of files to the sync
> queue and can trigger file-lock conflicts:
>
> ```bash
> python -m venv /path/outside/repo/mdcast-venv
> /path/outside/repo/mdcast-venv/bin/pip install -e ".[dev]"
> ```
>
> With [uv](https://docs.astral.sh/uv/) — faster, and what this checkout uses:
>
> ```bash
> uv venv --python 3.14 /path/outside/repo/mdcast-venv
> uv pip install --python /path/outside/repo/mdcast-venv/bin/python -e ".[dev]"
> ```
>
> Then set `python.defaultInterpreterPath` in `.vscode/settings.json` to that
> interpreter. The `dev` extra pulls in `basedpyright`, `lxml-stubs` and
> `pytest`; `lxml-stubs` is what lets type checkers resolve the `lxml.etree`
> symbols used by the converters.

## Usage

### `mdcast docx2md` — Word to Markdown

Convert a `.docx` file to Markdown and extract all images into an `img/` subfolder of the result folder.

```bash
mdcast docx2md <input.docx> [output_dir] [--asset-dir <dir>] [--toc-placeholder <comment>]
```

- `<output_dir>` is optional; defaults to `<input_stem>/` next to the source file, with the Markdown named `<input_stem>.md`
- An explicit `.md` file path is still accepted as the second argument
- Extracted images go to `<result_dir>/img/` (override with `--asset-dir`)
- A real Word TOC field is replaced by `<!-- TOC -->` instead of its cached entries (override with `--toc-placeholder`; pass an empty string to keep cached entries)
- Prints `{"md_path": "...", "by_page": {...}}` JSON to stdout

**Examples:**

```bash
mdcast docx2md report.docx
# → produces report/report.md + report/img/

mdcast docx2md report.docx out --asset-dir out/pictures
# → produces out/report.md, images in out/pictures/
```

### Library call

```python
from mdcast.converters.docx2md import convert

md_path, by_page = convert("input.docx")
# → input/input.md + input/img/
# by_page == {1: ["rId4.png", ...], 2: [...], ...}
```

### `mdcast docx2template` — Word to reusable template

Build a `.docx` template that keeps the source document's styles, numbering,
theme, headers/footers, images, section properties and Word TOC field. Only
the replaceable main body is removed and marked for `md2docx`.

```bash
mdcast docx2template <input.docx> [template.docx] [--content-start <heading>]
```

- `<template.docx>` defaults to `<input_stem>.template.docx`
- `--content-start` selects the heading where the replaceable body begins; without it, the first heading after the TOC is used
- The TOC field is never rewritten — Word regenerates it after opening the output

**Example:**

```bash
mdcast docx2template manual.docx manual-template.docx \
  --content-start "User Account & Preferences"
```

### Library call

```python
from mdcast.converters.docx2template import convert

template = convert("manual.docx", "manual-template.docx", content_start="User Account & Preferences")
```

### `mdcast pptx2md` — PowerPoint to Markdown

Convert a `.pptx` file to Markdown, extract images into `img/`, and preserve slide
structure, tables, and swimlane diagrams. Like `docx2md`, its output is **deterministic**
(no AI rewriting), making it suitable as a preprocessing step for knowledge-base
ingestion and RAG pipelines. See the [pptx2md README](src/mdcast/converters/pptx2md/README.md)
for details.

```bash
mdcast pptx2md <input.pptx> [output_dir] [--asset-dir <dir>]
```

- `<output_dir>` is optional; defaults to `<input_stem>/` next to the source file, with the Markdown named `<input_stem>.md`
- An explicit `.md` file path is still accepted as the second argument
- Extracted images (and rendered swimlane diagrams) go to `<result_dir>/img/`
- Prints `{"md_path": "...", "by_page": {...}}` JSON to stdout
- Slides containing flowcharts / swimlane diagrams are rendered to a cropped PNG via
  LibreOffice; falls back to structured text when LibreOffice is unavailable

**Examples:**

```bash
mdcast pptx2md deck.pptx
# → produces deck/deck.md + deck/img/

mdcast pptx2md deck.pptx out --asset-dir out/pictures
# → produces out/deck.md, images in out/pictures/
```

### Library call

```python
from mdcast.converters.pptx2md import convert

md_path, by_page = convert("input.pptx")
# → input/input.md + input/img/
# by_page == {1: ["page-01-img-01.png", ...], 2: [...], ...}
```

The deterministic output structure of `pptx2md` (slide boundaries, chunking strategy,
field metadata, image and encoding conventions, no-rewrite policy, etc.) is documented
in the converter's own README: see
[pptx2md README · Output specification](src/mdcast/converters/pptx2md/README.md#output-specification).

### `mdcast md2docx` — Markdown to Word

Convert a Markdown file to a Word `.docx` document. The mapping is the **exact
inverse** of the `docx2md` output contract, so a Markdown file produced by
`docx2md` converts back into an equivalent Word document — and the round trip
is idempotent. See the [md2docx README](src/mdcast/converters/md2docx/README.md)
for the full mapping tables.

```bash
mdcast md2docx <input.md> [output.docx] [--template <template.docx>]
```

- `<output.docx>` is optional; defaults to the source file's name with a `.docx` extension
- `--template` renders into a template made by `docx2template`, preserving the original formatting and Word TOC field
- `<!-- TOC -->` becomes a real Word TOC field in no-template mode
- Lists are real Word numbering paragraphs; `--template` also renders GFM tables and embedded images with the template's formatting, while no-template mode degrades them to plain text
- Prints `{"docx_path": "..."}` JSON to stdout

**Examples:**

```bash
mdcast md2docx report.md
# → produces report.docx

mdcast md2docx report.md out/report.docx
# → produces out/report.docx

mdcast md2docx report.md out/report.docx --template manual-template.docx
# → produces out/report.docx using the template's original formatting
```

### Library call

```python
from mdcast.converters.md2docx import convert

out_path = convert("input.md", "out.docx")
out_path = convert("input.md", "out.docx", template="manual-template.docx")
```

### `mdcast validate` — Validate converter output (CI)

Check that Markdown produced by `docx2md` / `pptx2md` satisfies the deterministic contract:

- anchor comments (`<!-- Page N -->` / `<!-- Slide N -->`) are unique and strictly increasing
- every image reference resolves to a local file relative to the Markdown document

```bash
mdcast validate <markdown-or-folder> [<path> ...] [--kind auto|docx2md|pptx2md]
```

- Accepts a `.md` file or a result folder containing exactly one `.md` (for example the `deck/` folder produced by `pptx2md`)
- `auto` detects `Page`/`Slide` anchors; use `--kind` to require one form
- Prints `{"ok": true|false, "results": [...]}` JSON to stdout and violation details to stderr
- Exits with status `1` on any violation, so it can be called directly from CI

```bash
mdcast validate report deck
# → validates report/report.md and deck/deck.md

mdcast validate outputs/deck.md --kind pptx2md
```

### Library call

```python
from mdcast.validator import assert_valid_output, validate_output

report = validate_output("deck/deck.md")
assert report.ok

assert_valid_output("report")  # raises ValidationError on any violation
```

## Output contract

The `docx2md` / `pptx2md` converters produce **deterministic** output (no AI rewriting),
with a stable, reliable structure — well suited as a preprocessing step for knowledge-base
ingestion and RAG pipelines. The detailed `pptx2md` specification is in the
[pptx2md README](src/mdcast/converters/pptx2md/README.md#output-specification); for
`docx2md` see the [docx2md README](src/mdcast/converters/docx2md/README.md), and for
`md2docx` see the [md2docx README](src/mdcast/converters/md2docx/README.md#output-contract).
Use `mdcast validate` to assert anchor ordering and image resolvability in CI.

## Roadmap

- [x] `md2docx` — Markdown to Word (.docx), symmetric with `docx2md` (idempotent round trip)
- [x] `docx2template` + `md2docx --template` — render Markdown into a source-format template with an untouched Word TOC field
- [x] Deterministic output contract (slide anchors, chunking strategy, field metadata, no-rewrite policy) — see each converter's README
- [x] Output validator: assert the deterministic contract (unique & monotonically increasing anchors, all image references resolvable) for CI
- [x] `md2docx`: real Word list styles (both modes), GFM tables and embedded images (template mode)
- [ ] `md2pptx` — Markdown to PowerPoint (.pptx)
- [ ] Optional speaker-notes extraction (pptx2md already documents a `python-pptx` reference implementation)
