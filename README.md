# pi-filler

![pi-filler logo](logo.png)

[![pipeline
status](https://gitlab.com/Joao-O-Santos/pi-filler/badges/main/pipeline.svg)](https://gitlab.com/Joao-O-Santos/pi-filler/-/commits/main)
[![npm
version](https://img.shields.io/npm/v/pi-filler.svg)](https://www.npmjs.com/package/pi-filler)
[![npm
downloads](https://img.shields.io/npm/dt/pi-filler.svg)](https://www.npmjs.com/package/pi-filler)
[![license](https://img.shields.io/npm/l/pi-filler.svg)](https://gitlab.com/Joao-O-Santos/pi-filler/-/blob/main/LICENSE)

**Deterministic DOCX, PDF, PPTX, and XLSX tooling for Pi.**

`pi-filler` covers document tasks that do not fit an ordinary Markdown
workflow. It delegates conversion and PDF extraction to mature
command-line tools while keeping DOCX, PPTX, and XLSX mutations narrow,
transactional, and inspectable.

The project is experimental and pre-1.0. The README documents the
current main branch; the npm badge shows the currently published
version, which may not yet contain every feature described here.

## Install

Install the published package:

``` sh
pi install npm:pi-filler
```

Or install the current main branch for development and unreleased
features:

``` sh
pi install git:https://gitlab.com/Joao-O-Santos/pi-filler.git
```

External programs are required only for the operations listed under
[External tools](#external-tools). XLSX operations run locally through
Node.js and do not require an office suite.

## Tool and operation matrix

The extension exposes one `filler` tool:

``` text
format: docx | pdf | pptx | xlsx
action: read | search | write | patch | compose | export
view: text | formatting | image | structure | review | comments
```

For an ordinary PDF text read use `filler({ path: "paper.pdf" })`; add
`query` to search. The `.pdf` extension is case-insensitive. PDF read
defaults to text even with explicit `format` and `action`. Explicit
selectors remain supported; other formats and mutations require both
`format` and `action`. Irrelevant fields are rejected.

`format` names the document or target format, not every input: DOCX and
PPTX writes take Markdown at `path`, and XLSX writes take a workbook
template at `path` plus CSV at `source_csv`. Choose a supported
combination and supply only its relevant fields:

| Format | Action | View | Required additional fields |
|---------------|---------------|---------------|---------------------------|
| DOCX | `read` | `text` | optional `track_changes` |
| DOCX | `read` | `formatting` | none |
| DOCX | `read` | `structure` | optional `structure_part`, `structure_offset`, `structure_limit` |
| DOCX | `read` | `review` | optional `review_offset`, `review_limit` |
| DOCX | `read` | `image` | `output`; optional `first_page`, `last_page` |
| DOCX | `search` | `text` or omitted | `query`; optional `ignore_case`, `track_changes` |
| DOCX | `write` | omitted | Markdown `path`, `output`; optional `reference_docx` |
| DOCX | `patch` | omitted | `output` and exactly one of `patches`, `docx_layout`, `tracked_replace`; optional `dry_run` except with `tracked_replace` |
| DOCX | `compose` | omitted | shell `path`, distinct `output`, `docx_compose`; optional `dry_run` |
| PPTX | `read` | `text` or `formatting` | none |
| PPTX | `read` | `image` | `output`; optional `first_page`, `last_page` select converted PDF pages, not slide indices |
| PPTX | `search` | `text` or omitted | `query`; optional `ignore_case` |
| PPTX | `write` | omitted | Markdown `path`, `output`; optional `reference_pptx` |
| PPTX | `patch` | omitted | `output`, `pptx_patches`; optional `dry_run` |
| PDF | `read` | `text` or omitted | optional `first_page`, `last_page`, `ocr` |
| PDF | `read` | `image` | `output`; optional `first_page`, `last_page` |
| PDF | `search` | `text` or omitted | `query`; optional `first_page`, `last_page`, `literal`, `ignore_case`, `ocr` |
| PDF | `read` | `comments` | none |
| PDF | `patch` | omitted | distinct `output` and `pdf_comments` (approximate native-text highlights) and/or `pdf_comment_edits`; optional `dry_run` |
| PDF | `export` | omitted | Office `path`, distinct `.pdf` `output`; DOCX defaults to `wordcraft` when installed and needs `wordcraft_review` with it; XLSX defaults to `gridcraft` (no disjoint print areas); PPTX uses `libreoffice` |
| XLSX | `read` | `structure` | none |
| XLSX | `read` | `image` | `output`; optional `first_page`, `last_page` select resulting workbook print pages |
| XLSX | `write` | omitted | template `path`, `source_csv`, `sheet`, A1 `start_cell`, `output`; optional `column_map` |
| XLSX | `patch` | omitted | `output` and either `sheet` with A1 `range`/`xlsx_patches`, `sheet` with `xlsx_formula` / `xlsx_formulas`, `xlsx_formula_sheets` without `sheet`, or `xlsx_recalculate: true` alone; optional `dry_run`, `overwrite_original` |

PDF `write` and XLSX search are unsupported; Office-to-PDF conversion
uses `export`, not `write`. Compose/export never accept
`overwrite_original`. Parameters irrelevant to the chosen operation fail
explicitly instead of being ignored.

Paths resolve relative to Pi's current working directory; absolute paths
and Pi-style paths prefixed with `@` are also accepted. Output must not
alias a Markdown reference document or source CSV. DOCX, PPTX, and XLSX
patches and XLSX writes can replace their primary input with
`overwrite_original: true`. Markdown-to-DOCX and PPTX writes cannot. For
image reads, `output` is a directory (existing or ending in `/`) or a
PNG prefix. Results list files named `prefix-N.png` (physical PDF page
N, without zero-padding), not inline images. In a directory the source
stem becomes the prefix; a suffix `.png` on an explicit prefix is
optional. Success replaces matching numbered PNGs, including old padded
names and pages outside the selected range. Unnumbered files are not
cleaned up. An affected file must not alias the source, including via
symlink or hard link. Use a fresh prefix to retain earlier renders.

`first_page` and `last_page` select 1-based inclusive pages. Both must
be positive, and `first_page` cannot exceed `last_page`. Use
`start_cell` like `A2` and `range` like `A2:D10`; a range may also be
one cell.

XLSX writes skip the first CSV record by default and preserve fields as
text by default. `dry_run: true` still requires `output`, but it does
not create or replace it.

Example calls:

``` ts
filler({
  format: "pdf",
  action: "search",
  path: "paper.pdf",
  query: "registered report",
  ignore_case: true
})

filler({
  format: "xlsx",
  action: "write",
  path: "template.xlsx",
  source_csv: "results.csv",
  sheet: "Results",
  start_cell: "A2",
  output: "completed.xlsx",
  dry_run: true
})
```

Results may be truncated. For a truncated PDF text read, use a page
range; for PDF, DOCX, or PPTX search, narrow the query. PDF search can
also use a page range. Dry runs still read and validate all local
inputs.

## PDF operations

- Text reads use LiteParse Markdown with `## Physical page N` boundaries
  and `pagination: original` in details. The default selects all pages;
  inclusive `first_page` defaults to 1 and `last_page` to the end.
  Details report `totalPages`, selected `firstPage`, and actual
  `lastPage` (null if beyond the end), plus byte truncation metadata. A
  truncated result says so in the text and gives a continuation page to
  reread; `lastPage` describes the selection, not visible coverage. If
  one page still truncates, inspect its image. A past-end selection
  explicitly reports that no pages were returned. Page numbers are
  physical, not printed labels. PDF text, search, and image reads
  require `node` on PATH and LiteParse's optional native addon. Current
  upstream distributes addons for macOS and Windows x64/arm64, Linux
  glibc x64/arm64, and Linux musl x64; other platforms may not work.
  Reinstall optional dependencies on the target platform if the addon is
  missing. Selection is bounded to 100,000 pages and extracted text to
  32 MiB; narrower ranges can recover from the latter limit. Input PDFs
  are limited to 32 MiB regardless of page selection; use a smaller PDF
  file for that limit. Individual batches of 100 pages have a 30-second
  timeout and 10 MiB subprocess output limit. Extraction is lossy and
  may omit non-text content; inspect images when uncertain.
- Search matches individual lines of LiteParse's extracted PDF text. It
  scans all physical pages by default; `first_page` and `last_page`
  select an inclusive range (maximum 100,000). `query` is a Unicode
  JavaScript regular expression by default (not pdfgrep syntax); use
  `literal: true` for literal text and `ignore_case: true` to ignore
  case. Queries are limited to 8,192 UTF-16 code units. Results include
  `page N:` excerpts and a count of all matching lines, even when
  excerpts are truncated (2,000 lines or 50 KiB). The local cancellable
  child takes the path and query over stdin, not command arguments. It
  limits input PDFs to 32 MiB and the whole search to 30 seconds; limit
  failures return no partial results. Select fewer pages or simplify the
  regex if a search times out.
- OCR defaults to off. For a scan, use `ocr: true` on PDF text read or
  search, preferably with a narrow page range. LiteParse's built-in
  Tesseract recognizes English only; it may miss or misread text. It
  does not add a PDF text layer or enable highlights on scans. Set
  `TESSDATA_PREFIX` to the directory containing existing
  `eng.traineddata`. If unset, pi-filler checks `/usr/share/tessdata`
  and `/usr/share/tesseract-ocr/5/tessdata`. Missing or unreadable data
  fails before LiteParse loads. The helper uses a temporary HOME and
  cache, removed after use; nothing is installed in your HOME. No remote
  OCR server is configured. Current LiteParse would download missing
  language data; preflight and staging avoid that path in the current
  release. This is not a network sandbox or offline guarantee.
- Comments (`patch`, `pdf_comments`) add approximate native-text
  highlights using local LiteParse word boxes, without OCR. Each item
  names a 1-based `page`, a case-sensitive `text` phrase that must match
  exactly once in the page's extracted word order, a `comment`, and an
  `author`. The phrase can be one word or span words and lines. Unusable
  geometry is rejected; placement is not guaranteed even when text
  matches. Inspect the output visually if placement matters. New
  highlights require a regular PDF up to 32 MiB and unrotated target
  pages; signature fields block patching. One call accepts 1 to 100
  items and publishes one atomic output after validation. The input is
  not modified. Patch results return counts, pages, and new comment ids,
  never comment or highlighted text.
- Edits (`patch`, `pdf_comment_edits`) replace text on supported PDF
  annotations, including comments made by other applications. Use ids
  from `view: comments` or a prior patch result; stale or unknown ids
  fail the whole call. One call accepts 1 to 100 edits and may combine
  them with `pdf_comments` in one atomic output. Author and geometry are
  preserved. Rich-text formatting is removed so replacement text is
  consistent across viewers.
- Listing (`read`, `view: comments`) returns supported annotations with
  `/Contents` or `/RC` as JSON: `id`, `page`, `subtype`, `author`,
  `comment`, `anchor` (when known), `inReplyTo` (when linked), and
  `modified`. The full list is unpaginated and may contain sensitive
  text and authors; read it only when needed. Popup and widget
  annotations are excluded. Replies can be listed and edited, but this
  tool cannot create replies or delete comments. Existing unique
  `pi-filler:` ids are preserved. Other comments get content-bound ids
  unless already assigned a pi-filler locator; editing promotes a
  locator into `/NM` so it remains stable in the output. Changing an
  annotation before editing makes its locator stale. Indirect strings
  and supported indirect rich-text streams are resolved; unsupported or
  undecodable rich-text streams and colliding effective ids fail closed.
  FreeText edits discard `/AP` to avoid stale visible text; viewers may
  regenerate a default appearance.

### Page images (PDF and Office)

LiteParse screenshots render the PDF CropBox, not the full MediaBox, at
96 DPI rather than the previous 150 DPI. AcroForm appearances may be
missing; form rendering is disabled and PDF actions are not run. Use a
separate viewer when you need the full MediaBox, form fidelity, or
higher resolution; there is no automatic browser fallback. Office image
reads use the same path after LibreOffice converts the source to a
temporary PDF. XLSX images show workbook print pages, not an arbitrary
worksheet selection.

The 1-based inclusive range defaults to the whole PDF (page numbers up
to 100,000). `last_page` past the end is clipped; `first_page` past the
end fails. Each call accepts up to 20 existing pages and 64 MiB total
PNG output. The original or temporary PDF must fit 32 MiB, regardless of
the range. Rendering is cancellable with a 30-second LiteParse timeout.
Failed or cancelled renders before publication preserve earlier images.
Publication replaces files individually, not as one atomic set.

## DOCX operations

- Text reads and search use Pandoc Markdown, not GFM. `track_changes`
  defaults to `accept`; choose `reject` for pre-edit text or `all` for
  insertion/deletion spans and comments. This selects an extraction
  view; it does not perform native Word acceptance or rejection.
- Image reads convert DOCX through LibreOffice and then render the
  resulting PDF pages.
- Writes convert Pandoc Markdown into a validated DOCX, including
  supported native review spans and anchored comments. Smart typography
  is disabled, preserving literal quotes and dashes. An optional
  reference DOCX supplies styles and layout defaults; conversion is not
  a lossless round trip of existing Word layout, comment threads, or
  every revision type.
- Formatting reads inspect page setup, margins, sections, line and page
  numbering, comments, inserted/deleted tracked-change markers, and
  common core metadata.
- Review reads return comment IDs, bounded text/author/date fields,
  main-document anchor excerpts, and supported legacy reply/resolution
  metadata. They never edit comments or resolve threads.
- Patches change first-section page setup, margins, line numbering, page
  numbering, and common core metadata. Alternatively, `tracked_replace`
  makes a narrow tracked text replacement using an optional separate
  executable.

### Tracked replacement

For near-final DOCX files where fidelity and preserving unrelated
package parts matter, prefer this route over conversion round-trips when
the requested tracked text edit is supported. It is not a renderer or a
general editor and does not support untracked edits or guarantee Word
fidelity.

Use `format: "docx"`, `action: "patch"`, `path`, `output`, and exactly
one `tracked_replace` object instead of `patches`. Omit `view` and
`dry_run` (even `false` is rejected). The object accepts only:

- `old`: nonempty string containing the literal text to match;
- `new`: string containing replacement text; an empty string deletes;
- `author`: nonempty string for the revision author;
- `expected_sha256`: optional lowercase, 64-hex-digit source hash.

Install `docxquisite` separately and make the executable available on
`PATH`; pi-filler never installs or downloads it. For example, from an
accessible toolkit checkout, run `uv tool install /path/to/docxquisite`
and ensure the uv tool executable directory is on `PATH`.
[Docxquisite](https://gitlab.com/Joao-O-Santos/docxquisite) is MIT
licensed. The output must differ from the input unless
`overwrite_original: true` is set; an existing distinct output is
replaced on success, and the source is replaced only in that explicit
case. Pi-filler probes protocol v1 capability, computes the source
SHA-256, checks any supplied expected hash, and passes its computed hash
to the toolkit for freshness checks. The final check is not a lock
against concurrent changes. On success, the result contains `output`,
`source_sha256`, and `output_sha256`; pi-filler independently hashes the
output and checks it against the toolkit's result.

Replacement requires one unique literal match within a single text run
in a simple main-document paragraph or table. Existing basic insertions,
deletions, and unthreaded comments may be retained outside the target
paragraph under strict structural checks, with no comment range
enclosing the target. Threaded comments, complex revisions, fields,
other stories, cross-run matches, signed packages, and other unsupported
structures are rejected. This does not accept or reject revisions or
edit comments. Structural validation does not establish Microsoft Word
behavior or visual fidelity; inspect a copy in the target application.

The request, including text and author, is sent locally over stdin, not
command-line arguments. It remains sensitive in process memory and
pipes; protect these and the output file. Normal results omit the
requested text, author, and toolkit diagnostics. A transport,
subprocess, or protocol failure during replacement can leave the output
in an unknown state. Inspect any output before retrying; pi-filler does
not automatically retry or clean it up. Cancellation and timeout
terminate the direct child only, not necessarily its descendants.

### Review inspection and formatting patches

Review pagination uses zero-based `review_offset` (default 0) and
`review_limit` (default 20, maximum 50). A byte budget may return fewer
records; follow `nextOffset` until it is null. Comment text is capped at
1,000 Unicode code points and anchor excerpts at 200, with truncation
flags; author/date fields are bounded to 128/64 UTF-16 code units.
Ranges include insertion and deletion text, not an accepted-view
projection. Point anchors show paragraph context. A missing anchor means
not found in the main document, not necessarily a damaged comment.
Legacy `commentsExtended` metadata supports resolution and reply-parent
reporting where matched; additional modern thread features may be
unsupported and are reported as warnings. This is not native Word
acceptance/rejection or a complete review-history export.

DOCX page dimensions and margins use twips (twentieths of a point); 1
inch is 1,440 twips. Page setup, margins, line numbering, and page
numbering patches apply to the first section only. Core-metadata patches
apply to the document.

`clearCoreMetadata` clears common `docProps/core.xml` fields. It does
**not** remove comment authors, revision authors, or every possible
identity-bearing property and must not be described as anonymization.

Untouched ZIP package parts remain content-identical. Edited XML parts
are parsed and serialized again, so their lexical formatting, prefixes,
or element ordering may change.

### Document layouts and template shells

`read`, `view: structure` discovers 1-based paragraph and table indexes
within one story. `structure_part` defaults to `word/document.xml`;
`stories` lists available document/header/footer parts, and
`sectionReferences` maps section number and default/first/even
header/footer references to parts. Offset is zero-based (default 0),
limit defaults to 50 (maximum 100), and byte limits may return fewer
paragraphs; follow `nextOffset`. Text excerpts, runs, attributes,
tables, and metadata are bounded. Large records may omit run/property
details. Only explicit properties and `docDefaults` are shown, **not** a
resolved style/theme cascade or effective appearance.

Use `docx_layout` instead of `patches` for explicit presentation rules:

``` json
{
  "format": "docx", "action": "patch",
  "path": "body.docx", "output": "shaped.docx",
  "docx_layout": {
    "paragraphs": [
      {"from": 1, "to": 8, "clearStyle": true, "clearRunStyle": true,
       "font": "Times New Roman", "size": 11, "line": 360},
      {"from": 1, "alignment": "center", "underline": true},
      {"from": 2, "to": 7, "keepNext": true, "keepLines": true},
      {"from": 8, "keepNext": false}
    ],
    "imageBounds": {"width": 15, "height": 9}
  }
}
```

Rules address indexes in the original story and run in order, before row
clones. `to` defaults to `from`. `part` selects the same story names as
structure reads. Font `size` uses half-point increments in points;
`line` uses 240ths of an automatic line (360 = 1.5). `before`, `after`,
`left`, and `hanging` use nonnegative twips. Alignment is left, center,
right, or both. `clearStyle` removes the direct paragraph style and
`clearRunStyle` removes direct ordinary character styles; neither clears
inherited defaults. Explicit font/size avoid accidental Heading sizes.
Typography applies to ordinary text runs and paragraph marks, never math
or embedded text boxes. `keepNext`, `keepLines`, and `pageBreakBefore`
accept true or false, so the last paragraph can terminate a grouped
block. `clearPageBreaks` removes explicit page breaks, retaining
line/column breaks. The audit reports explicit `pageBreaks` counts.

`cloneRows: [{table, row, count, content, labels?}]` inserts copies
after a 1-based original row in a 1-based outer table. `count` is
1--100; `content` must be `keep` or `clear_text`. Optional `labels` has
one first-cell replacement per new row. Widths, heights, borders,
shading, and `gridSpan` merges survive. Vertical/legacy horizontal
merges, nested tables, fields, drawings, references and
unique-ID-bearing rows are conservatively refused. Paragraph identity
attributes are removed from new rows. `clear_text` clears text, not cell
formatting.

`imageBounds` requires both width and height in cm. DrawingML image
extents shrink proportionally without upscaling; VML is preserved but
not resized. A 9 cm height limit can help keep a diagnostic plot with
its options, but **rendering is still necessary**. Layout edits refuse
revisions/content controls in the selected story, signatures, macros,
malformed packaging, invalid XML characters, and input/output aliases.
Dry runs validate without replacing outputs. Intentional same-path
layout patches require `overwrite_original: true`.

For cover preservation, first generate and shape a separate donor DOCX,
then compose it into a shell:

``` json
{
  "format": "docx", "action": "compose",
  "path": "template.docx", "output": "new-document.docx",
  "docx_compose": {
    "body_path": "shaped.docx",
    "replace_from": "REPLACE_BODY",
    "body_from": "BODY_START"
  }
}
```

Anchors match exactly one direct-body paragraph, across its text runs,
without trimming. `replace_from` and the complete following shell body
are removed; the cover prefix and final section survive. `body_from` is
included (omit it to import all donor body elements). Section/header/
footer parts, cover VML/logo, images and fields are retained, not
rebuilt from styles. Composition requires a separate output from
**both** inputs, also rejecting filesystem aliases, and supports
`dry_run`. Optional `expected_sha256` checks the shell hash. Results
report both input hashes, changed parts, counts and unresolved
dependencies (empty on success); freshness rechecks are not file locks.

Imported images, content types, supported external HTTP(S)/mailto
hyperlinks, style dependencies, ordinary numbering, drawing IDs and
bookmarks are remapped. Donor defaults are materialized in an imported
base style without changing cover defaults. Ambiguous or missing
**used** styles, differing referenced themes,
fields/notes/comments/revisions, multiple sections, donor VML, internal
hyperlinks, picture numbering, and unsupported relationships fail before
publication. Unused ambiguous styles are not imported. A Pandoc
reference may lack a style Pandoc uses (`FirstParagraph` or
`VerbatimChar`); shaping with explicit typography and
`clearStyle`/`clearRunStyle` is one deliberate way to remove those
dependencies.

This is not a generic OOXML merge or confidentiality sanitizer. Removed
body text is not left hidden in `document.xml`, but old ancillary
package parts can remain. Review those before distributing confidential
templates. Inspect a rendered copy; structure alone cannot establish
pagination or Microsoft Word equivalence.

### Final PDF export

``` json
{"format":"pdf", "action":"export",
 "path":"review.docx", "output":"review.pdf", "wordcraft_review":"markup"}
```

DOCX export defaults to `wordcraft-cli` when available. Choose
`wordcraft_review: "clean"` to omit printed review markup or `"markup"`
to request printed comments and tracked changes. If the intended review
visibility is unclear when WordCraft is used, confirm it rather than
guessing; WordCraft requires this choice. Explicit LibreOffice and
eligible missing-WordCraft fallback do not require it. WordCraft uses
`--strict`, which refuses missing glyphs or missing/undecodable pictures
reported by the renderer. It does not request field updates or accept a
password. Inspect the PDF: `clean` is not a confidentiality sanitizer.

With neither backend nor review specified, DOCX silently uses
LibreOffice only when `wordcraft-cli` is confirmed missing on `PATH`
(POSIX). If a review mode was requested, export fails rather than
substituting LibreOffice, which does not guarantee either WordCraft
review mode. You can explicitly set `export_backend: "wordcraft"` for
DOCX or `"libreoffice"` for DOCX/PPTX/XLSX. Explicit choices and probe
or conversion errors never fall back. Do not pass `wordcraft_review`
with explicit LibreOffice.

PPTX uses LibreOffice. Pandoc/Weavon handles semantic PPTX conversion,
not slide rendering.

XLSX defaults to `gridcraft-cli`. Use `export_backend: "gridcraft"` to
require it or `"libreoffice"` to deliberately select LibreOffice. With
no explicit choice, LibreOffice is used only if `gridcraft-cli` is
confirmed missing on POSIX. XLSX results distinguish
`backendSelection: "default"`, `"explicit"`, or `"missing-gridcraft"`.
Import warnings, print-area refusals and conversion failures do not
switch renderers.

GridCraft targets visible worksheets. This wrapper inspects print names
in `xl/workbook.xml` and accepts at most one explicitly scoped,
sheet-qualified absolute A1 area per sheet. GridCraft 0.20.0 was
observed omitting later disjoint areas, so those requests fail before
conversion. This check is not a print preview: it does not verify that
every sheet, range or page was printed. If refused, adjust a copy or
explicitly choose LibreOffice and inspect all pages. LibreOffice may
print hidden sheets with print areas, and either backend may recalculate
formulas or disclose hidden information indirectly. Review the PDF
locally before sharing; do not read private workbook or PDF contents
into model context just to export. Office image reads and XLSX
recalculation still use LibreOffice.

Export copies the source into a private temporary directory under a
neutral name. LibreOffice uses an isolated profile. The PDF must load
and have at least one page before atomic replacement; WordCraft and XLSX
PDFs are limited to 128 MiB for validation. Subprocess diagnostics and
document contents are not returned. Backend failure or cancellation
before publication leaves an existing output intact.

Results return `output`, `pageCount`, backend name/version, warnings,
and `wordcraftReview` for a WordCraft export. If temporary-file cleanup
fails, the result or error warns that private files may remain without
exposing their paths. Treat exported PDFs (including XLSX print pages)
as sensitive as their inputs. Use only trusted local files and
executables; staging is not sandboxing.

There is no `dry_run`, page selection, or in-place export. No backend
guarantees Microsoft Office fidelity or detects orphaned blocks or
overflow. Use PDF image reads separately for visual inspection. Use
Pandoc (or Weavon as `pandoc`) for semantic text conversion and
generation, and docxquisite only for the supported narrow tracked edit.

## XLSX operations and privacy

Existing spreadsheet cell values, CSV fields, formula contents, and
comments are processed locally and are not returned to the model. A
formula supplied in `xlsx_formula`, `xlsx_formulas`, or
`xlsx_formula_sheets` is tool input and visible to the agent. When a
deterministic XLSX write or patch does not require inspection, do not
read CSV or cell contents into model context merely to perform it.
Structural results may contain sheet names, ranges, dimensions, counts,
merged-range addresses, hidden row and column ranges, changed package
parts, and write status---not cell or CSV contents. Layout-range arrays
are capped and report whether they were truncated; this metadata can
reveal limited layout and occupancy information.

- `read` with `view: "structure"` reports workbook and worksheet shape.
- `read` with `view: "image"` renders workbook print pages through
  LibreOffice to numbered PNG files; it does not select a sheet.
  `first_page` and `last_page` select resulting print pages.
- `write` fills an existing workbook template from CSV.
- `patch` changes formatting or layout while preserving cell contents,
  or sets explicit ordinary formulas atomically.

CSV writes skip the first record by default (`has_header: true`) and
preserve fields as text by default (`value_mode: "text"`). Automatic
mode recognizes only empty values, numbers, and booleans; it does not
infer dates or formulas. `column_map` optionally maps selected source
columns, using either 1-based CSV ordinals or exact CSV headers, to
unique absolute XLSX column letters, such as `{ "1": "A", "2": "C" }`.
Positive decimal keys without leading zeros are ordinals, not header
names; do not mix key types. Header mapping requires `has_header: true`
and unique headers across the CSV header row. Sheet names are
case-sensitive for writes and formatting patches, but case-insensitive
for formula patches. The entire write fails if mapped destination cells
intersect an existing formula or merged range.

XLSX patches support bold, italic, font size, six-digit RGB fills,
horizontal and vertical alignment, wrapping, Excel number-format codes,
uniform borders, column width, and row height. Output is validated and
atomically replaced only after successful processing.

### Adding or editing formulas

All formula patches require `output`, distinct from `path` unless
`overwrite_original: true` explicitly permits replacing the source. For
one worksheet, pass its name as `sheet` and exactly one of
`xlsx_formula` (single cell) or `xlsx_formulas` (atomic batch), instead
of `range` and `xlsx_patches`:

``` ts
filler({
  format: "xlsx",
  action: "patch",
  path: "template.xlsx",
  sheet: "Results",
  output: "with-formula.xlsx",
  xlsx_formulas: [
    { cell: "B2", formula: "=SUM(B3:B10)" },
    { cell: "C2", formula: "=B2*2" }
  ],
  dry_run: true
})
```

A batch accepts 1--1,000 explicit targets on one sheet. Duplicate
case-normalized cells (such as `b2` and `B2`), empty or oversized
batches, and conflicting patch fields are rejected. All targets are
validated before publishing one output; a failure leaves existing output
unchanged. Absent cells are created; existing values or formulas are
replaced, preserving cell styles. There is no fill-down or
relative-reference translation: supply each formula explicitly. Batch
results include normalized `cells` in request order and `formulaCount`;
single-cell results retain `cell`. Neither returns formulas or values.

For an atomic edit across worksheets, use `xlsx_formula_sheets` instead
of `sheet`, `xlsx_formula`, `xlsx_formulas`, `range`, and
`xlsx_patches`:

``` ts
filler({
  format: "xlsx",
  action: "patch",
  path: "template.xlsx",
  output: "with-formulas.xlsx",
  xlsx_formula_sheets: [
    { sheet: "Results", formulas: [{ cell: "B2", formula: "=SUM(B3:B10)" }] },
    { sheet: "Summary", formulas: [{ cell: "A1", formula: "=Results!B2" }] }
  ]
})
```

Each group requires exactly `sheet` and nonempty `formulas`. There must
be 1--1,000 targets total, with unique normalized cells per sheet and no
repeated worksheet targets. Formula worksheet names resolve
case-insensitively; aliases resolving to the same worksheet part are
rejected, as are ambiguous workbook names or part mappings. Every sheet
and target is checked before mutation, using one source load and one
atomic output publication, not sequential file edits. Dry runs validate
all sheets without writing. Results contain `sheets` in request order,
each with the workbook's `sheet` name, normalized `cells`, and
`formulaCount`, plus a total `formulaCount` and shared output metadata.
No formula or value contents are returned. Unrelated package parts
remain byte-identical at the part content level; edited worksheet XML is
reserialized. Existing single-sheet request and result shapes remain
supported.

`cell` must be one explicit, unmerged A1 cell. `formula` must start with
`=`, have a nonblank body, contain XML-safe characters without carriage
returns (CR), and be at most 8,192 UTF-16 code units long. Only `cell`
and `formula` are accepted in the object. The target's old value or
formula and cached value are removed; their contents are not returned.
The supplied formula is not evaluated or semantically validated. Other
formula caches remain unchanged and may be stale. Workbook flags request
automatic full recalculation on open once per operation; they do not
perform or guarantee recalculation. In one synthetic headless
LibreOffice 26.8.2.2 reopen/export, the edited cell recalculated but its
dependent cell retained a stale cached value. Verify recalculation in
the target application before relying on results.

### Recalculating cached values

`xlsx_recalculate: true` (with `output`, optionally `dry_run` and
`overwrite_original`, but no other patch fields) recomputes every
formula cell's cached value with headless LibreOffice and writes only
those values. It forces LibreOffice to recalculate OOXML on load through
a temporary profile, converts a copy, and copies each formula cell's
result type and value (numbers, text, booleans, and error values such as
`#DIV/0!`) into the original worksheet XML. Formula text, inputs, and
unrelated parts are unchanged; worksheet XML is re-serialized. Results
are calculated by LibreOffice, not Excel, so function coverage, locale
and volatile functions can differ. Workbooks with external links are
refused. The source is modified only when `overwrite_original: true` is
requested; values are not returned. Check `written`: when there are no
formula cells, it is false and the output is left untouched, even if it
already exists. Requires `libreoffice` on PATH.

Formula edits discard a conventional `xl/calcChain.xml` calculation
order cache and its workbook relationship and content-type override.
`changedParts` includes the removed part and edited metadata. This also
happens during validation for a dry run, without writing any files.
Nonstandard, orphaned, or ambiguously linked chains are rejected. Chain
removal does not calculate formulas or clear dependent cell caches.

Formula editing rejects signed packages, shared, array, and data-table
formulas, unsupported extension or formula metadata, ambiguous sheet,
row, cell or relationship structures, and other unsupported workbook
structures. It validates a temporary sibling package before atomic
replacement of the distinct output; the input is not intentionally
modified. `dry_run: true` validates without creating or replacing
output.

Formulas can invoke external references or other potentially unsafe
behavior when a spreadsheet application later opens the workbook. Treat
formula input and output as untrusted where appropriate; review them
before opening in an application that evaluates formulas.

XLSX support does not provide cell-content reads or search, formula
evaluation or automatic formula generation, spreadsheet scripting, or
manipulation of charts, pivots, macros, comments, named ranges, tables,
data validation, conditional formatting, or external data.

## PPTX operations

- Text reads and search convert PPTX through Pandoc to GFM Markdown.
- Writes convert GFM Markdown into a validated PPTX; an optional
  reference PPTX supplies Pandoc presentation styles.
- Formatting reads report slide dimensions, slide count, and common core
  metadata.
- Patches change slide dimensions, common core metadata, and targeted
  text in slide text paragraphs. Text replacements may target one
  1-based slide or all slides. They can span formatted text runs, with
  replacement text inheriting the first run's formatting.
- PPTX-to-Markdown extraction is semantic and lossy: it is not a
  reversible representation of positions, animations, themes, or all
  presentation objects.

Slide dimensions use EMUs (English Metric Units); 914,400 EMUs equal one
inch. PPTX image reads convert slides through LibreOffice to PDF and
render numbered PNG files. `first_page` and `last_page` select pages of
the converted PDF, which can differ from original slide indices when
LibreOffice omits hidden slides.

## Output and mutation behavior

DOCX, PPTX, and XLSX writes and ordinary patches stage files in a
private sibling directory, validate them, and publish by atomic rename
with owner-only file permissions on POSIX. Tracked replacement instead
uses the separate toolkit's publication mechanism described above. PDF
and office image rendering similarly protects prior output until the new
render succeeds.

An existing distinct output is replaced when an operation publishes.
DOCX, PPTX, and XLSX write and patch outputs must differ from all inputs
unless `overwrite_original: true` is supported and the output names the
primary input. An intentional in-place edit replaces the real original,
not its symlink. A different hard-linked name is refused; use the input
path instead.

Where supported, `dry_run` validates the requested operation and inputs
without creating or replacing output; its required `output` path is
still validated. It is not supported for tracked replacement.

## External tools

Required for the corresponding operations:

- `pandoc` (or Weavon available under that name) for DOCX/PPTX text
  conversion, search, and generation;
- `libreoffice` for PPTX PDF export, DOCX/XLSX PDF export when selected
  or eligible for fallback, Office image reads, and XLSX recalculation
  (isolated temporary profiles);
- [WordCraft](https://github.com/storytold/wordcraft)'s `wordcraft-cli`
  for preferred or explicitly selected DOCX PDF export (not the desktop
  app); pi-filler does not install or download it;
- [GridCraft](https://github.com/storytold/gridcraft)'s `gridcraft-cli`
  for preferred or explicitly selected XLSX PDF export; pi-filler does
  not install or download it;
- Node.js on `PATH` and the LiteParse native addon for PDF text reads,
  search, new highlight comments, and PDF or Office page screenshots;
- separately installed `docxquisite` on `PATH` for DOCX tracked
  replacement only.

Missing required executables produce an error. For automatic DOCX
export, eligible missing-WordCraft fallback is silent; the result still
names the actual renderer.

## Development and release

``` sh
npm install
make verify
make site
```

`make verify` runs typechecking, lint and formatting checks,
deterministic tests, project-wide line/function coverage checks, and
`npm pack --dry-run`. `make site` builds the static site after changes
to documentation. Some integration tests use `pdftotext` to check
rendered PDFs; it is not required by the extension itself.

Dependencies and CI actions follow current upstream releases rather than
being pinned. GitLab is canonical; GitHub may mirror the repository,
verify it, and publish GitHub Pages.

## License

[MIT](LICENSE)
