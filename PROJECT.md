# Project

## Objective

Build `pi-filler`, a small deterministic document helper for Pi that
fills DOCX, PDF, PPTX, and XLSX workflow gaps without requiring a full
office suite.

## Intended use

The extension supports manuscript and journal-submission work: text
extraction, page-aware PDF search, selective PDF rendering, DOCX
generation, formatting inspection, narrow Word-format patches, and
privacy-preserving spreadsheet template filling and formatting.

## Scope

Pandoc or Weavon (available as `pandoc`) handles semantic DOCX and PPTX
conversion. LiteParse handles PDF text, search, and static page
screenshots with physical page numbers, plus approximate highlighting of
native PDF text. Targeted Word and presentation patches operate on OOXML
inside their packages. XLSX operations parse workbook OOXML and CSV data
locally, mutate only needed package parts, and return structural
metadata rather than spreadsheet contents.

LibreOffice converts Office files to temporary PDFs for LiteParse
screenshots and provides final PPTX PDF export. Final XLSX PDF export
prefers GridCraft and refuses disjoint print areas. Final DOCX PDF
export prefers strict WordCraft with an explicit review-visibility
choice. Both allow LibreOffice fallback on POSIX only for a missing CLI,
never for a failed render or an explicit backend or review request.
Final export identifies the actual renderer but does not establish
Microsoft Office fidelity or content coverage. Docxquisite remains a
narrow tracked-edit tool, not a conversion backend. Template-oriented
DOCX operations include restricted cover/body composition, indexed
explicit story formatting, row cloning, and image bounding. PDF comments
add highlight annotations to existing text, and can list and edit text
on supported existing annotations. General PDF writing, deleting
comments, forms, and other PDF patching are outside the current scope.

## Constraints

Keep the project small, deterministic, inspectable, and suitable for
short-lived agents. Prefer Node.js and mature command-line primitives
over broad wrappers. Track current upstream releases instead of pinning
versions.

GitLab is canonical and is the only release authority. GitHub is a
mirror for verification and Pages.

## Current state

The current pre-1.0 source implements:

- one `filler` tool with explicit DOCX/PDF/PPTX/XLSX operation
  combinations and default PDF text read/search on `.pdf` paths;
- bounded, cancellable, finite-time external command execution;
- isolated per-conversion LibreOffice profiles, cleaned on all exits;
- LiteParse PDF text reads with all-page batching, explicit physical
  page boundaries and original pagination, bounded page-aware LiteParse
  search with total matching-line counts, and bounded 96 DPI CropBox
  screenshots of PDF or Office-converted pages. Form appearances may be
  missing and PDF actions are not run; use a separate viewer when
  fidelity matters;
- opt-in approximate English OCR for PDF text reads and search, using
  existing Tesseract language data and temporary HOME/cache isolation;
  highlights still use native text only;
- transactional PDF highlight comments (`pdf_comments`) using
  approximate LiteParse word boxes for exact-once native phrases on
  unrotated pages, plus listing and editing textual comments on
  supported non-widget/non-popup annotations, using `@cantoo/pdf-lib`
  (MIT);
- DOCX Pandoc Markdown text/search with accepted, rejected, or all
  revision views, plus validated transactional generation;
- bounded read-only comment inspection with main-document anchors,
  legacy resolution/reply metadata, and pagination;
- prefix-flexible, order- and text-preserving DOCX OOXML inspection and
  conservative first-section patches;
- transactional ordinary patching with dry runs and relationship
  validation;
- optional DOCX tracked replacement via a separately installed
  `docxquisite` executable on `PATH`, without automatic installation or
  download;
- restricted template-shell composition with hashes, imported style/
  numbering/image dependencies, distinct-output publication and refusal
  of unsupported dependencies;
- indexed, bounded DOCX story audits and explicit font/spacing/indent/
  keep-chain/page-break controls, safe row cloning and two-dimensional
  DrawingML image bounds;
- explicit Office-to-PDF export with validated output, backend/version,
  and page counts: DOCX prefers strict WordCraft with explicit
  clean/markup visibility; XLSX prefers GridCraft, with explicit backend
  selection and missing-GridCraft fallback evidence; LibreOffice uses
  isolated profiles for PPTX and selected or eligible fallback DOCX/XLSX
  exports;
- deterministic regression tests for the supported surface;
- content-free XLSX layout inspection, mapped CSV-to-template filling,
  primitive automatic typing, formula and merged-range protection,
  narrow style/layout patches, restricted single-cell and atomic
  explicit single- and multi-worksheet batch formula patches, and
  optional image rendering through LibreOffice;
- Pandoc-based PPTX text extraction, GFM generation, slide rendering,
  and narrow transactional OOXML patches;
- package-owned prompt guidance that keeps deterministic XLSX processing
  local when the model does not need spreadsheet contents.

The repository version may be ahead of the npm release shown in the
README badge. Tagging and publication require explicit instruction.

## Boundaries

`clearCoreMetadata` is deliberately narrower than anonymization. It
clears common core metadata fields but does not promise removal of every
possible author or identity trace.

DOCX tracked replacement accepts `tracked_replace` instead of `patches`
with nonempty string `old`, string `new` (empty deletes), nonempty
string `author`, and optional lowercase 64-hex `expected_sha256`. It
requires a separate output (an existing one is replaced on success; the
source only with `overwrite_original`), rejects `view` and `dry_run`
even when false, and probes protocol capability before use. It computes
a source hash, checks the optional expected hash, passes the computed
hash for freshness checks, and verifies the output hash. Freshness
checks are not a lock. Publication requires hard-link support. Text and
author travel over local stdin, not command-line arguments; pipes,
memory, and output still require protection. Results omit requested
text, author, and toolkit diagnostics. A subprocess, transport, or
protocol failure can leave an unknown output; inspect it before
retrying. There is no automatic retry or cleanup, and timeout or
cancellation terminates only the direct child.

Replacement is limited to a unique literal single-run match in a simple
main-document paragraph or table. Basic existing revisions and
unthreaded comments outside the target paragraph may be retained only
under strict checks and without an enclosing comment range. Threaded
comments, complex revisions, fields, other stories, cross-run matches,
signed packages, and other unsupported structures are rejected. There is
no accept/reject or comment editing. Structural validation does not
establish Microsoft Word behavior or visual fidelity; inspect a copy in
the target application.

Untouched DOCX, PPTX, and XLSX package parts are preserved byte-for-byte
at the part content level. Edited XML parts are reserialized and are not
promised to be lexically identical to their originals.

`xlsx_recalculate: true` is an in-scope XLSX request that recomputes
cached formula results with headless LibreOffice on a temporary copy and
writes only the resulting cached values into a distinct output. It
refuses external links, forces LibreOffice to recalculate OOXML on load
through a temporary profile, and reports counts and warnings without
values. Results are not Excel results, and no separate recalculation
engine is implemented.

Existing spreadsheet cell values, CSV fields, formula contents, and
comments are tool-local data. Supplied `xlsx_formula`, `xlsx_formulas`,
or `xlsx_formula_sheets` formulas are tool input visible to the agent.
Normal XLSX results and errors expose only structural or operational
metadata. That metadata may include worksheet names, ranges, dimensions,
counts, merge addresses, hidden ranges, changed parts, and output paths.
Bounded layout metadata can reveal limited layout and occupancy
information, but not cell values or CSV contents. A formula patch uses
`sheet` and exactly one of `xlsx_formula: { cell, formula }` (single
cell) or `xlsx_formulas: [{ cell, formula }, ...]` (1--1,000 explicit
targets on one sheet), instead of `range` and `xlsx_patches`, with an
input `path` and `output`, distinct unless `overwrite_original: true`
permits replacing the source. Duplicate case-normalized cells, empty or
oversized batches, extra object keys, and conflicting patch fields are
rejected. All targets are validated before publishing one output through
the shared formula-edit path. Absent cells are created and existing
values/formulas are replaced with styles preserved; there is no
fill-down or reference translation. Batch results report normalized
`cells` and `formulaCount`; single-cell results retain `cell`, never
contents. Multi-worksheet requests instead use
`xlsx_formula_sheets: [{sheet, formulas: [{cell, formula}, ...]}, ...]`,
mutually exclusive with `sheet`, `xlsx_formula`, `xlsx_formulas`,
`range`, and `xlsx_patches`. Nonempty groups accept at most 1,000
targets total, unique normalized cells per sheet, and unique resolved
worksheet parts. Formula sheet names resolve case-insensitively;
ambiguous workbook names and part aliases are rejected. One shared
engine loads the source once, validates every sheet/target before
mutation, and publishes once; old single-sheet request/result shapes
remain supported. Multi-sheet results contain `sheets` with canonical
names, normalized cells and per-sheet counts, plus total `formulaCount`,
never contents. Each target is one explicit unmerged A1 cell; each
formula starts with `=`, has a nonblank XML-safe body without CR, and is
at most 8,192 UTF-16 code units. Optional `dry_run` validates without
writing. The old target contents and cache are removed, not returned;
other caches may be stale. Automatic full recalculation flags are
requested once per operation, not evaluation or a guarantee. Signed
packages, complex formulas, unsupported extension or formula metadata,
and ambiguous structures are rejected. Conventional calculation chains
are discarded with their unique workbook relationship and content-type
override; nonstandard or ambiguous chains are rejected. `changedParts`
includes the removed chain and edited metadata. This does not calculate
formulas or clear dependent caches. Output is validated and atomically
replaced; the source is modified only on explicit overwrite. Formula
text is not semantically validated and may trigger unsafe behavior on
later opening, so review untrusted input and output. XLSX support does
not calculate formulas or provide arbitrary content extraction or
spreadsheet programming. PPTX support does not promise arbitrary XML
editing or automatic layout repair; it preserves unsupported
presentation parts but does not manipulate charts, SmartArt, animations,
transitions, notes, masters, themes, or embedded objects.

Model-facing schema descriptions and prompt guidance should make a valid
format/action/view combination possible in one call, distinguish source
and output path roles, state defaults and units, and make result limits
and the XLSX privacy boundary clear before a call.

PDF comments write Highlight annotations with comment text and author.
`view=comments` lists annotations that have textual `/Contents` or
`/RC`, except popup containers and form widgets; replies are listed with
a resolvable parent id. `pdf_comment_edits` edits comments from any
application while preserving subtype, geometry, author, and unrelated
annotations. Existing unique `pi-filler:` IDs are preserved; other
annotations use content-bound locators checked against the annotation
and array position. Effective ID collisions fail closed. Editing
persists a locator as `/NM`. Indirect strings and supported indirect
rich-text streams are resolved; unsupported or undecodable rich-text
streams are rejected. Rich-text formatting is dropped on edit to prevent
stale display text. FreeText edits remove `/AP` to avoid an old
appearance showing stale text; viewers may regenerate a default. Replies
can be edited but not created; comments cannot be deleted. Listing
deliberately returns comment text. Patch results return only counts,
pages, and new IDs, never comment or highlighted text. Highlight
creation rejects rotated pages. Signature fields block patching;
encrypted PDFs that cannot be loaded without a password are unsupported.
New highlights require a regular PDF up to 32 MiB. Matching is literal,
case-sensitive, and whitespace-separated in LiteParse extraction order;
ligatures, hyphenation, or column-crossing phrases may be reported as
not found. Highlights use approximate word boxes without OCR; usable
geometry is required, but visual placement is not guaranteed. Inspect
placement locally when it matters. Appearance streams are generated by
the project, not Acrobat or Word.

## Current direction

Prefer an eventual PdfCraft migration for PDF mutation rather than
retaining pdf-lib or making strict matching the long-term design; its
capabilities and preservation behavior still need evaluation. Current
PDF comment matching and safety limits remain in force until replaced.
LiteParse replaces Poppler for page images, accepting CropBox framing,
possible missing form appearances, and lower resolution. Office image
reads still use LibreOffice for pagination, not a unified Office text
view. Weavon reflows documents; its role in the common viewing pipeline
remains undecided. See PLAN.md for remaining work.

Keep package-specific usage guidance with `pi-filler` itself. The
registered tool schema, `promptSnippet`, and `promptGuidelines` are the
integration surface; do not add a separate Pi Sych skill or a registry
that duplicates this package-owned knowledge.

Prefer deterministic local XLSX operations when filling or formatting
can be completed without exposing workbook or CSV contents to the model.
When that transformation does not require inspection, do not read CSV or
cell contents into model context merely to carry it out. Use model
interpretation only when the task actually requires semantic inspection.

## Definition of done

- The schema, prompt guidance, README, and architecture description
  agree with implemented behavior.
- Model-facing descriptions make valid calls and safe follow-up calls
  possible without inventing unsupported operations or output semantics.
- Regression coverage protects the key schema and prompt commitments,
  including PPTX conversion, targeted OOXML patches, rendering, and
  content-free XLSX mapping, layout inspection, and rendering;
  project-wide line and function coverage remain above 90%.
- Durable state, generated site files, and synchronization fingerprints
  reflect the accepted documentation; verification passes.

## Immediate next step

Keep PDF export as a thin integration, not a document validator.
GridCraft 0.20.0 with `sheets: "all"` silently omitted the second
disjoint area on the fixture in `test/gridcraft-export.test.ts`. Keep
the targeted print-area check and do not automatically retry refusals
with another backend. Inspect PDFs locally before sharing.

GridCraft XLSX recalculation is deferred. Its headless CLI can run
`formulas.calculateNow={}` and save XLSX, but a successful save does not
establish that every exported cache is a fresh, faithful result. In a
synthetic two-sheet workbook tested with the digest-verified official
Linux GridCraft 0.20.0 CLI, ordinary arithmetic, cross-sheet references,
text (including empty text), booleans and division errors exported as
expected. To reproduce the failures, start with the synthetic workbook
in `test/xlsx-recalc.test.ts` and run the CLI as follows:

``` sh
gridcraft-cli run --in input.xlsx --cmd 'formulas.calculateNow={}' \
  --cmd 'formulas.errorChecking={}' --out output.xlsx
```

Replacing `S!B1` with `1+` and setting its cache to 925 left that stale
value in the successful export; `'T 2'!A1` recalculated to 926.
Replacing the formula with `B1+1` instead produced a full reported
calculation count (7), while the XLSX writer serialized the internal
circular error and its propagated error as numeric zero, even when
`S!B1` started with no cache. Those zeros pass a structural type/value
check.

The `calculateNow` count is an aggregate over calculation passes, not
per-cell proof of recalculation. `formulas.errorChecking` reported the
circle but did not report the skipped formula; its error entries are
bounded and include formula text. The existing cache graft cannot rely
on either signal as a complete result contract. Revisit with a strict
headless API that identifies each freshly evaluated scalar cache and
refuses skipped calculations, spills and unrepresentable errors, or with
a separately justified restricted input profile and tests proving the
same guarantees. Recalculation still uses only LibreOffice.

Template layout implementation is complete for the bounded operations
above. Effective-style resolution, generic OOXML merging, contact
sheets, automatic orphan/overflow detection, and visual comparison
remain outside the implemented surface. Composition is not a
confidentiality sanitizer; old ancillary template parts may remain.
Render and review outputs in the target application. See Verification
below for checks and limits. Repository fixtures, names and examples are
entirely synthetic; private inputs and identifying paths are excluded.

CI installs LibreOffice and the docxquisite toolkit from its default
branch for verification. Poppler remains a test-only dependency for
`pdftotext` checks of Office PDFs. The LiteParse tests use its native
addon and synthetic documents. A separate verify job runs the synthetic
WordCraft clean/markup export with the latest stable Linux CLI, checking
its GitHub release digest before extraction. Another job does the same
for the synthetic GridCraft XLSX print and visibility test. Both fail if
their real test cannot run. The pages job installs only pandoc. Pipeline
445b353 passed on GitLab. Possible PDF follow-ups, each needing an
accepted decision first: popup display in real viewers, creating
replies, and deleting comments.

## Previous action

Fixed DOCX patch corruption of order, whitespace, and numeric-looking
text; preserved namespace bindings and section-property order. Switched
DOCX conversion to native Pandoc Markdown with explicit revision views,
isolated LibreOffice profiles, and added bounded read-only comment
inspection. Added preservation, real-Pandoc round-trip, profile cleanup,
review pagination, and malformed-metadata regression tests. Scope stays
narrow: no general Word editing engine, native acceptance/rejection, or
complete modern comment-thread support.

Repaired current-upstream schema typing with native TypeBox enums and
compile-time/runtime regression checks. Kept Markdown formatting with
the repository formatter instead of Biome's newly enabled formatter.
Added public DOCX/PPTX routing and failed-conversion preservation tests,
retaining all existing tests and restoring line coverage. Enabled the
existing GitHub Pages workflow on the mirror; Pages had been disabled.
Added bounded retries for transient Pandoc release-request failures and
private installer temporary-file cleanup, with offline subprocess tests
for recovery, exhausted attempts, client/rate-limit errors, and cleanup.

## Verification

LiteParse screenshots passed `make verify` with the real local
`docxquisite` launcher (304 passed, none skipped in each run, 97.88%
line and 97.05% function coverage); `make site` passed. Synthetic tests
check real PNGs, physical ranges, rotation, CropBox clipping, omitted
AcroForm appearances, cancellation after staging, and actual DOCX, PPTX,
and XLSX conversion through LibreOffice. This verifies the tested Linux
x64 glibc path, not general viewer fidelity or other platforms. The
migration removes the production Poppler dependency and adds 30
production source lines (7,849 to 7,879 nonblank, non-comment-only lines
under `src/`).

Optional PDF OCR passed `make verify` with the local `docxquisite`
launcher and `make site`. A synthetic raster PDF exercised English
recognition and physical-page search with LiteParse 2.26.0. Tests also
cover the disabled default, missing or invalid data, and temporary
HOME/cache cleanup after success, failure, and cancellation. The native
OCR test ran on Linux x64; it does not establish recognition accuracy
across documents or offline behavior under future upstream versions.

LiteParse PDF highlights passed `make verify` with a real local
`docxquisite` launcher (298 passed, none skipped in each run, 97.88%
line and 97.70% function coverage); `make site` passed. Synthetic
regressions check actual PDF quads, annotation bounds and appearance on
cropped and multiline text, reject ambiguous and missing anchors and a
viewport mismatch, and preserve outputs on failures. This verifies
fixture geometry, not placement fidelity across PDF documents or
viewers.

LiteParse input handling passed `make verify` (298 tests passed, none
skipped in each run, 98.13% line and 97.71% function coverage) with a
local docxquisite launcher; `make site` passed. Synthetic tests cover
oversized input, POSIX FIFO rejection, and line- and byte-limited search
excerpts with complete counts. The 30-second timeout wording is not
exercised by a full-duration timeout test.

LiteParse PDF search passed `make verify` (296 tests passed, none
skipped in each run, 98.12% line and 97.70% function coverage) with a
local docxquisite launcher; `make site` passed. Synthetic PDFs cover
regex and literal matching, case, physical page selection, counting
across batches after excerpt truncation, and cancellation of a
backtracking query. These checks do not establish OCR support or visual
fidelity.

LiteParse result and runtime fixes passed `make verify` (297 tests
passed, none skipped in each run, 98.17% line and 97.71% function
coverage) with a local docxquisite launcher; `make site` passed. The
installed Pi CLI uses a Node shebang; its package also defines a
Bun-compiled binary. The helper now uses Node on PATH instead of
assuming Pi's executable is Node. Synthetic tests cover past-end and
truncated notices, continuation, and a missing parser dependency without
forwarding diagnostics. Native addon availability was exercised only on
Linux x64 glibc; other platforms and a standalone Pi binary were not
tested.

LiteParse PDF viewing passed `make verify` (295 tests passed, none
skipped in each run, 98.15% line and 97.71% function coverage) with a
local docxquisite launcher; `make site` passed. Synthetic tests include
101 physical pages, selection, cancellation and truncation. These tests
do not establish OCR, visual fidelity or extraction coverage.

PDF default routing passed `make verify` (292 tests passed, none skipped
in each run) using a temporary local docxquisite launcher; `make site`
passed. The routing regression uses synthetic command fixtures and
retains the existing PDF extraction and search engines.

Simplified PDF export passed `make verify` (258 passed, none skipped in
either test run; 97.89% line and 98.02% function coverage). Local
synthetic tests exercise WordCraft 0.21.0 clean and markup, GridCraft
0.20.0 visible worksheets and print areas, and LibreOffice 26.8.3.1
explicit and missing-GridCraft routes. The real docxquisite tests used a
temporary launcher for the local checkout. Import warnings and
conversion failures leave prior PDFs intact and suppress renderer
diagnostics. Previously, raw GridCraft printed two pages and omitted the
second disjoint area on the synthetic fixture; LibreOffice printed all
three. The wrapper still rejects that GridCraft request. The tests do
not establish renderer fidelity, coverage or confidentiality.

DOCX default routing passed `make verify` with 255 tests passed and one
skipped (`docxquisite` unavailable); the real WordCraft test ran.
`make site` and `git diff --check` passed. For the synthetic review
fixture, Poppler confirmed WordCraft 0.21.0 clean included inserted text
but not deletions or the comment; markup included all three. Ordinary
LibreOffice 26.8.3.1 export included the deletion but not the comment,
so it matched neither requested WordCraft review mode on this fixture.

PDF export path and cleanup regressions failed on the previous code and
passed after the fixes. `make verify` passed: 253 passed, one skipped
(`docxquisite` unavailable). `make site` passed. The targeted CI test
passed locally using the latest stable WordCraft (0.21.0, downloaded and
SHA-256 verified) and Pandoc 3.14; GitLab was not run locally.

WordCraft export passed `make verify`: 252 tests, 251 passed and one
skipped (`docxquisite` unavailable on PATH). Coverage was 97.75% lines,
97.98% functions and 86.91% branches. `make site` and `git diff --check`
passed. A synthetic DOCX generated with Weavon 0.3.0 as `pandoc` was
exported with the installed WordCraft CLI 0.21.0 in both review modes.
Poppler confirmed the base and insertion text in both PDFs and the
synthetic comment and deleted text only in the markup PDF. This checks
review visibility for that fixture, not visual or Word equivalence.

Template composition, story layout and PDF export passed `make verify`:
247 tests, 246 passed and one existing test skipped because
`docxquisite` was unavailable on PATH. Line, function and branch
coverage were 97.68%, 98.15% and 87.25%. `make site` and
`git diff --check` passed. The synthetic end-to-end test fabricates
raster data, a VML panel, merged/styled table rows, header/footer fields
and grouped body text, uses isolated Pandoc user-data paths, exports two
PDF pages, checks retained package parts and text placement, and renders
both pages. This is not pixel comparison or Microsoft Word
certification. No private content, identifying paths or document
artifacts are repository fixtures. Two independent clean-context privacy
reviews inspected repository and publication surfaces and detected no
publication blocker; this is not a confidentiality guarantee.

PDF highlight comments passed `make verify`: 200 tests, 199 passed, one
skipped because `docxquisite` was unavailable on PATH; line, function,
and branch coverage were 97.87%, 97.62%, and 86.35%. Real `pdftotext`
anchoring tests skip when Poppler is missing. Rendering was checked
manually with `pdftoppm`; the regression suite does not pixel-compare
output.

Calculation-chain invalidation passed `make verify`: 176 tests, 175
passed, one skipped because `docxquisite` was unavailable on PATH. Line,
function, and branch coverage were 97.56%, 97.98%, and 87.10%. The lint
step retained five pre-existing explicit-any warnings in formula safety
tests. New deterministic tests cover chain removal for single, batch,
and multi-sheet requests, dry runs, cache limits, unchanged parts,
privacy, and transactional refusal of malformed or ambiguous packaging.
These chain fixtures are synthetic, not Microsoft Excel compatibility
certification. Existing LibreOffice tests also ran; reopening can retain
stale dependent caches despite recalculation flags. No dependencies were
installed and no commit, tag, push, or release was created. `make site`
and `git diff --check` also passed.

## Previous verification

At the previous verification, 82 tests passed with no skips, including
real Pandoc conversion; line/function/branch coverage is
96.65%/97.20%/83.08%. Site build also passed. Each intermediate atomic
tree was independently checked with `make verify`. Git signing remains
enabled.
