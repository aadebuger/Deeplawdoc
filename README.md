# Deeplaw

Two command-line tools for assembling Chinese legal-document PDFs from a JSON spec, with proper embedded CJK fonts, whole-page image fallback for scanned PDFs, and Excel-table rendering.

- **`law_to_pdf.py`** — compiles statute articles, whole PDF documents, and Excel tables into a single "statute compilation" PDF.
- **`evidence_to_pdf.py`** — builds an evidence dossier / analysis report PDF, and can also export a companion evidence-directory `.docx`.

Both tools embed and subset CJK fonts via [`fpdf2`](https://github.com/py-pdf/fpdf2) (which, unlike reportlab, handles CFF/PostScript CJK fonts correctly), and share the same low-level layer. `evidence_to_pdf.py` imports helpers from `law_to_pdf.py`, so **keep both files in the same directory.**

## Requirements

- Python 3.9+
- `fpdf2` (required)
- `python-docx` — reading `.docx` bodies, and exporting the evidence-directory docx
- `pypdf` — extracting text from text-layer PDFs
- `openpyxl` — reading Excel tables (`law_to_pdf.py`)
- `pdf2image` + [poppler](https://poppler.freedesktop.org/) — rendering PDF pages to images (scanned / `as_image` / `pdf_dir`)
- `pillow` — reading image dimensions for clean scaling

Fonts: on macOS the tools auto-detect a system CJK font (Songti / PingFang / STHeiti); on Linux they fall back to Noto CJK. Use `--font /path/to/font.ttf|otf|ttc` to override.

Install ad-hoc with [uv](https://github.com/astral-sh/uv) (no virtualenv needed):

```bash
uv run --with fpdf2 --with python-docx --with pypdf --with openpyxl --with pdf2image --with pillow \
    python law_to_pdf.py spec.json
```

On macOS, install poppler once for image features:

```bash
brew install poppler
```

---

## `law_to_pdf.py`

Compiles a statute corpus + direct PDF/Excel sources into one PDF, driven by a `spec.json`.

```bash
uv run --with fpdf2 --with python-docx --with pypdf --with openpyxl --with pdf2image \
    python law_to_pdf.py spec.json \
    --law-dir ./law \
    --output compilation.pdf
```

`spec.json` can be passed positionally, via `--spec`, or auto-found next to the script.

### Spec structure

```json
{
  "title": "Statute Compilation",
  "subtitle": "Case No. (20XX) X-Court-Admin-First-No.XX",
  "spec": [
    { "category": "I. Procedural Law", "laws": [ /* law entries */ ] }
  ]
}
```

Each law entry is one of three kinds:

**1. Corpus match** — looks up a statute file in `--law-dir` (JSON / DOCX / PDF) and extracts specific articles.

```json
{ "label": "Administrative Procedure Law",
  "match": ["行政诉讼法"], "exclude": ["解释", "证据"],
  "articles": [10, 34, 70, 90] }
```

`articles` accepts a list of article numbers, `"ALL"` for the full text, or `[50, 2]` to render article 50 and highlight its 2nd paragraph (款). Order is preserved.

**2. PDF directive** — drops a PDF (or selected pages) in verbatim.

```json
{ "label": "Some Regulation", "pdf": "file.pdf", "pages": "1-", "as_image": true }
```

- `pages` is 1-based: `"4,100"`, `"3-8"`, `"15-"`, `"-4"`, or mixed `"3-8,12"`.
- `as_image: true` (or `"mode": "image"`) renders each page as a whole image, bypassing text extraction — essential for multi-column layouts, tables, and scanned documents. Without it, text-layer PDFs are extracted as text and pages with no text layer fall back to images automatically.

**3. Excel directive** — renders Excel sheets as gridded landscape tables with repeated headers.

```json
{ "label": "Authority List", "xlsx": "list.xlsx",
  "sheets": [
    { "name": "行政许可", "rows": 200, "include": true },
    { "name": "行政处罚", "rows": 3000, "limit": 100, "include": true }
  ] }
```

- Omit `sheets` to include all non-empty sheets.
- `sheets` can also be a plain array of names: `["行政许可", "行政处罚"]`.
- Per sheet: `include: false` skips it; `limit` (or `rows`) caps the number of output rows; `rows` alone is treated as a cap too. The header row is auto-detected.

### Options

| Flag | Meaning |
|------|---------|
| `--law-dir DIR` | corpus directory for `match` lookups and relative `pdf`/`xlsx` paths |
| `--output FILE` | output PDF path |
| `--title` / `--subtitle` | override cover text from the spec |
| `--font PATH` | CJK font file |
| `--recursive` | scan sub-directories of `--law-dir` |

See [`examples/law_spec.example.json`](examples/law_spec.example.json).

---

## `evidence_to_pdf.py`

Builds an evidence PDF and (for the dossier schema) a companion `.docx` directory. It auto-detects two JSON schemas:

- **Dossier** — top-level `spec` array, each category has `evidences`; each item has `label` + `desc` + a body source. Produces cover → directory table → per-evidence sections.
- **Analysis report** — top-level `evidence` array, each category has `items`; each item has analysis fields (`defect`, `issue`, `status`, etc.). Produces cover → overview table → per-evidence analysis sections.

```bash
uv run --with fpdf2 --with pdf2image --with pillow --with python-docx \
    python evidence_to_pdf.py evidence_spec.json \
    --output dossier.pdf --party "Zhang San"
```

Every evidence item starts on its own page. Page numbers in the directory/overview table are computed in a two-pass build and back-filled (single page `4`, span `5–7`).

### Dossier body sources & priority

For each evidence item, the body is taken from the first available source in this order (default, "image-first"):

```
pdf  →  pdf_dir  →  jpg / jpg_dir  →  txt / docx
```

Use `--body txt` to move text first.

| Field | Body source |
|-------|-------------|
| `pdf` | single PDF; `pages` selects pages, `as_image` forces image |
| `pdf_dir` | a folder of PDFs concatenated as one evidence, each page imaged |
| `jpg` | one image path, or an array of image paths, inserted in order (also `image`/`images`) |
| `jpg_dir` | a folder of images, auto-collected (also `image_dir`/`img_dir`) |
| `txt` | plain-text body (UTF-8 / GB18030 fallback) |
| `docx` | Word body (paragraphs + table cells); a `txt` field pointing at a `.docx` also works |

**Folder sorting (`pdf_dir` / `jpg_dir`).** Default `dir_sort` is `afterdash`: sort by the number *after* the first `-` in the filename (e.g. `0-149.pdf → 149`, `1-150.pdf → 150`). Override per item with `dir_sort`: `afterdash` (default) / `natural` (2 < 10) / `name` (plain lexicographic) / `lastnum` / `firstnum` / `mtime`.

### Directory docx

For the dossier schema, a directory `.docx` is generated alongside the PDF (template-styled: heading, party line, a 5-column table of `No. / Evidence Name / Proving Content / Page / Remarks`, and a signature footer). The page column uses the start–end pages computed for the PDF. The `Page` and `Remarks` columns are kept narrow so the name/content columns get the space.

| Flag | Meaning |
|------|---------|
| `--output FILE` | output PDF path |
| `--dir-docx FILE` | directory docx path (default: `<output>.目录.docx`) |
| `--no-dir-docx` | skip the docx directory |
| `--party NAME` | name filled into the docx directory |
| `--body txt\|image` | body source preference (default `image`) |
| `--evidence-dir DIR` | base directory for relative body paths |
| `--title` / `--subtitle` / `--font` | as in `law_to_pdf.py` |

### Console output

Each item prints a status line — `[√]`/`[缺]`, the source used (e.g. `PDF影印 N 页`, `TXT N 字`, `JPG×N`, `PDF目录影印 N 分册`). A summary at the end lists any missing file paths and any items left without a body.

See [`examples/evidence_spec.example.json`](examples/evidence_spec.example.json) (dossier) and [`examples/evidence_analysis.example.json`](examples/evidence_analysis.example.json) (analysis report).

---

## Notes

- All example specs in this repo use placeholder case numbers, names, and **relative** paths. Point the path fields at your own files (absolute or relative to `--law-dir` / `--evidence-dir`).
- Scanned PDFs with no text layer are rendered as images automatically; there is **no OCR** step — text is never reconstructed from scans, so layout is preserved exactly.
- The tools normalize exotic whitespace and private-use-area characters before rendering to avoid missing-glyph warnings.

## License

MIT
