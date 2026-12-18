# Architecture

`pi-filler` is a small Pi extension for deterministic document handling.
It delegates common document conversion and PDF extraction to mature
command-line tools and keeps Word-, presentation-, and
spreadsheet-specific mutations narrow and inspectable.

## Model-facing API

The extension exposes one `filler` tool with `format`, `action`, and
operation-dependent `view` fields:

``` text
format: docx | pdf | pptx | xlsx
action: read | search | write | patch | compose | export
view: text | formatting | image | structure | review | comments
```

DOCX supports text, formatting, structure, review, and image reads; text
search; Markdown-to-DOCX writes; explicit story layout patches; and
restricted cover/body composition. PPTX supports text, formatting, and
image reads; text search; GFM-to-PPTX writes; and narrow OOXML patches.
PDF supports text and image reads, text search, and highlight comments
on existing text, their edits, and listing. PDF export takes a
DOCX/PPTX/XLSX source. DOCX prefers WordCraft with an explicit review
mode; XLSX prefers GridCraft, and PPTX uses LibreOffice. XLSX supports
content-free structure and image reads, CSV-to-template writes,
formatting/layout patches, and restricted explicit formula patches.

For a case-insensitive `.pdf` path, omitted `action` selects search when
`query` is present, otherwise read; omitted `format` is inferred only
for PDF read/search. PDF read defaults to text, including explicit
reads. Other formats and mutations require explicit selectors. Existing
operation validation still rejects irrelevant fields.

Schema construction and static input inference both use TypeBox. Enums
remain flat string enums for provider compatibility.

The schema describes operation-specific path roles and defaults.
`format` selects the document or target format, rather than every input:
DOCX and PPTX writes take Markdown at `path` (with an optional
format-specific reference document), and XLSX write takes the workbook
template at `path` plus values from `source_csv`. Other operations use
`path` as the input document. Relative paths resolve from Pi's working
directory; a leading `@` is removed before resolution. Image `output` is
a directory (existing or ending in `/`) or PNG prefix. It creates
numbered PNG files and returns paths, not inline images.

The schema labels page fields as 1-based and inclusive, and XLSX cells
and ranges as A1 notation. `start_cell` supplies the write row and the
default upper-left column; explicit XLSX map destinations are absolute.
Unsupported combinations and operation-irrelevant parameters are
rejected explicitly. Paths and required query/output values cannot be
empty. DOCX, PPTX, and XLSX write and patch outputs must not alias an
input (including a reference document or source CSV). Where supported,
`overwrite_original: true` allows replacement of the primary input
through its own path or a symlink, not through another hard-linked name.
These checks are not a lock against concurrent path changes. `dry_run`
is supported for ordinary/layout DOCX patches, DOCX composition, PPTX
patches and XLSX writes/patches; it still requires an output path but
does not create or replace it. Export has no dry-run mode. DOCX
`tracked_replace` rejects `dry_run`, even `false`.

Prompt guidance supplies the compact operation matrix needed to choose a
valid call without retrying through invalid combinations. It names path
roles, required XLSX write and patch fields, PPTX patch fields, XLSX's
content-free privacy boundary, PDF search and XLSX write defaults,
page-range rules, and operation-appropriate narrowing of truncated
results.

That guidance is package-owned. The registered `promptSnippet` and
`promptGuidelines` travel with `pi-filler` and are the appropriate place
for stable usage principles that are not mechanical schema details. In
particular, they make local XLSX processing and non-return of workbook
and CSV contents salient to the model. When a deterministic XLSX write
or patch does not require inspection, the guidance also tells the model
not to read CSV or cell contents into context merely to perform it. Pi
Sych does not need a `pi-filler` skill, package registry entry, or
duplicated description.

## Processes

External commands run through a small local `execFile` adapter. Node.js
provides cancellation, finite timeouts, and maximum buffered output.
Timed-out commands are force-terminated. Termination targets the direct
child only, not necessarily its descendants. The adapter otherwise only
normalizes errors and missing-executable messages.

Executables are required only on the routes that use them. Semantic
DOCX/PPTX conversion calls `pandoc` (which can be Weavon exposed under
that name). PDF text, search, highlight anchoring, and page screenshots
use LiteParse in a Node child. Integration tests also use LiteParse to
check rendered PDF text. LibreOffice handles Office-to-PDF conversion
for image reads, PPTX PDF export, selected or eligible fallback
DOCX/XLSX PDF export, and XLSX recalculation. Each LibreOffice
conversion passes a separate temporary `UserInstallation` file URL,
preventing reuse of a live user profile or another conversion's profile.
Profiles and temporary PDFs are removed on success, failure, or
cancellation.

## PDF

LiteParse extracts PDF Markdown with explicit physical page boundaries,
including empty pages, with OCR off by default. Text reads default to
all pages, batching up to 100 pages at a time; inclusive selection is
limited to 100,000 pages. Details report original pagination, total page
count, selected first and actual last page (null for an empty
selection), and output truncation. The last page describes selection,
not visible coverage. Truncated content includes a notice and a page to
reread (possibly partially shown); a single oversized page requires
image inspection. Past-end selections explicitly report no pages. The
helper runs `node` from PATH, including when Pi is a standalone binary.
A parser import failure has a distinct path-free optional-addon recovery
message. LiteParse currently distributes native addons for macOS and
Windows x64/arm64, Linux glibc x64/arm64, and Linux musl x64; other
platforms may not work. Extracted text over 32 MiB fails rather than
silently dropping pages; select a smaller range. Each Node subprocess
opens inputs nonblocking where supported, rejects nonregular files, and
reads regular PDFs up to 32 MiB, has a 10 MiB output cap and a 30-second
timeout. Errors suppress source paths and parser diagnostics.
Cancellation terminates the direct child. Extraction is lossy and is not
a sandbox or a guarantee of content coverage. Concurrent source changes
are not locked; a changed page count across batches fails.

Search reads the PDF once and performs 100-page extraction batches and
line matching inside one local Node child. It validates physical page
coverage and defaults to all pages (maximum 100,000), or an inclusive
range. It matches each extracted text line once with a Unicode
JavaScript regex, case-sensitive unless `ignore_case` is set; `literal`
escapes regex metacharacters. The path and query go over stdin, not in
arguments. Regex execution cannot block the agent event loop. The same
32 MiB input cap applies; cancellation or the 30-second whole-search
timeout terminates the child without partial results. A malformed regex
reports a path- and query-free error. Input-size errors are distinct
from extracted-text limits; narrowing the page range cannot bypass the
input cap. Timeout errors suggest narrowing or simplifying.

The child keeps only the first matching lines that fit the excerpt
budget (2,000 lines or 50 KiB), but counts every matching line in the
selected pages. Output is bounded before it leaves the child. Excerpts
identify physical pages; tool details retain the total count and
truncation metadata without duplicating excerpts.

Only PDF text read/search accept `ocr: true`. Each OCR helper stages an
existing readable, nonempty regular `eng.traineddata` file from
`TESSDATA_PREFIX` (or, when unset, the two documented system locations)
before importing LiteParse. It explicitly selects the built-in Tesseract
backend, `eng`, and the staged `tessdataPath`. The parent assigns a
private temporary HOME, cache and temp location to the child only and
removes it after exit, including failure, timeout, or cancellation. No
remote OCR server is configured. LiteParse 2.26.0 attempts to download
missing language data; staging avoids that path in this release, not by
blocking network access. OCR is approximate and follows the same
selection, result, and timeout limits as ordinary extraction and search.
It does not modify the PDF.

PDF comments (`action: patch` with `pdf_comments`) match an exact
case-sensitive, whitespace-separated native phrase once in LiteParse's
extracted word order on the selected page, including across lines. The
child retrieves spatial word boxes without OCR once per requested page.
All pages use the bytes loaded for mutation, staged in an owner-only
temporary snapshot and removed after extraction, including on failure or
cancellation. Cleanup failure is reported without the path; private
files may remain. The child takes the snapshot path over stdin and uses
the same regular-file, 32 MiB input, 30-second per-child, 10 MiB output,
and cancellation bounds as text extraction. Parser diagnostics stay
private. Listing and edit-only requests do not run LiteParse.

For unrotated pages, top-left viewport boxes are mapped to PDF user
space at the CropBox origin. The annotation uses one `QuadPoints` quad
per word, enclosed by `Rect`. Missing or unusable geometry fails rather
than inventing a position. These boxes are approximate: matching does
not guarantee visual placement, especially for complex layouts. Each
Highlight stores `/Contents` (comment), `/T` (author), and a
multiply-blended appearance stream. Signature fields block patching.
Mutation uses `@cantoo/pdf-lib` (MIT, a maintained fork of pdf-lib) with
metadata updates disabled, validates every item before writing, and
publishes one atomic output. Dry runs validate without writing. Patch
results include counts, affected pages, and ids for new comments, never
comment or highlighted text.

`view: comments` lists non-popup, non-widget annotations with textual
`/Contents` or rich-text `/RC`, including replies through `/IRT`. It
returns the full unpaginated list, including sensitive authors and
comment text, modified dates, reply links when resolvable, and highlight
anchors when pi-filler stored them. Unique existing `pi-filler:` IDs are
preserved. Other annotations get a `pdf-comment:v1:` locator containing
the page, annotation-array position, and a SHA-256 fingerprint of the
annotation. Duplicate or missing names therefore remain distinguishable.
Indirect PDF strings are resolved for names, authors, and comment text;
indirect rich-text streams are decoded when supported by the PDF
library. The locator resolves only while the comment and its position
are unchanged; editing promotes that id into `/NM` so it stays stable in
the output. Effective ID collisions fail closed rather than selecting
either annotation. This is a stale-target check, not a cryptographic
identity or protection from a deliberately forged PDF. Unsupported or
undecodable rich-text streams are rejected.

Edits validate all ids before writing and preserve unrelated annotation
dictionaries, geometry, author, and subtype. They replace `/Contents`,
update `/M`, and remove `/RC` so an old rich-text body cannot conflict
with the new plain text; this drops rich formatting. FreeText edits also
remove `/AP` so an old appearance cannot keep showing stale text;
viewers may regenerate a default appearance. Popup containers and form
widgets are not comments for this interface. Replies are listed and
editable as ordinary annotations, but cannot be created or deleted.

Image reads run the same LiteParse helper for original PDFs and PDFs
converted by LibreOffice. It counts pages without extracting content,
then screenshots the selected physical pages with OCR and form rendering
disabled, so no PDF document actions are run. Results use the CropBox,
respect rotation, and target 96 DPI, down from 150 DPI. Form appearances
can be missing. Screenshots are for inspection, not proof of print or
viewer fidelity; Chromium or another viewer is separate, not a fallback.

The original or temporary PDF must be a regular file up to 32 MiB.
Selection defaults to the whole PDF: page numbers are 1-based,
inclusive, and bounded to 100,000. The end is clipped to the page count;
a start beyond the last page fails. Each call accepts up to 20 selected
pages and 64 MiB total PNG bytes; the PNG budget bounds staged output,
not native render memory. The child has a 30-second timeout, supports
cancellation, and suppresses parser diagnostics. No image bytes travel
through the subprocess pipe.

The child writes into a private staging directory cleaned on all exits.
The parent builds complete filenames inside the output directory and
reports `prefix-N.png` paths in physical PDF page order. After a
successful render it queues publication by the real output directory, so
equivalent directory and prefix spellings serialize. Before any
replacement or removal it checks cancellation and rejects affected paths
that alias the original source or temporary PDF. This is not a lock
against external path changes. Cleanup covers only numbered matches
(including padded names and pages outside the range), not an unnumbered
`prefix.png`. Use a fresh prefix to retain earlier renders. Publication
is per-file, not atomic across the whole set.

## XLSX

Existing XLSX cell values, CSV fields, formula contents, and comments
are tool-local and are not included in normal model-facing results or
errors. A formula supplied as tool input is visible to the agent.
Structural reads may report sheet names, active sheet, used ranges,
dimensions, counts for formulas, merges, and styled cells, plus bounded
merged-range addresses and hidden row and column ranges. This layout
metadata can reveal limited layout and occupancy information, but not
cell values or CSV contents.

`fflate` preserves package members and `fast-xml-parser` mutates only
the selected worksheets and, for style patches, `xl/styles.xml`.
Worksheet names are resolved through `xl/workbook.xml` relationships
rather than filename assumptions. `csv-parse` handles source CSV syntax.
Writes use inline strings by default, may infer only empty, numeric, and
boolean primitives in automatic mode, and never infer dates or formulas.
An optional column map maps selected source columns by either 1-based
ordinals or exact headers to unique absolute Excel columns. Positive
decimal keys without leading zeros are ordinals, not headers; key types
cannot be mixed. Header mapping requires `has_header: true` and a unique
CSV header row. Write and formatting-patch worksheet names are
case-sensitive; formula patch names resolve case-insensitively.
Destination formulas and merged ranges cause the entire write to fail.

Style patches cover bold, italic, font size in points, RGB fill,
alignment, wrapping, Excel number-format codes, and a uniform border.
Equivalent style components and cell formats are reused. Column width
uses Excel character-width units; row height uses points. Both apply to
the addressed range's columns and rows. Existing cell values and
formulas remain unchanged during formatting.

Every formula patch requires `path` and `output`. The output must be
separate unless `overwrite_original: true` permits replacing the source.
A single-worksheet patch requires `sheet` and exactly one of
`xlsx_formula: { cell, formula }` and
`xlsx_formulas: [{ cell, formula }, ...]`, instead of `range` and
`xlsx_patches`. Both use the same mutation path, not sequential file
writes. Batches accept 1--1,000 explicit targets on one sheet; duplicate
case-normalized cells, empty or oversized arrays, extra object keys, and
conflicting patch fields are rejected. All targets are checked before
publication. Absent cells are created and existing values or formulas
are replaced while preserving styles; there is no formula generation,
fill-down, or relative-reference translation. Batch results return
normalized `cells` in request order and `formulaCount`; single-cell
results retain `cell`. Neither returns values or formulas.

Multi-worksheet batches use
`xlsx_formula_sheets: [{sheet, formulas: [{cell, formula}, ...]}, ...]`,
mutually exclusive with `sheet`, `xlsx_formula`, `xlsx_formulas`,
`range`, and `xlsx_patches`. Groups and formula arrays must be nonempty,
contain no extra keys, and have at most 1,000 cell targets total.
Worksheet names resolve case-insensitively; duplicate exact requests,
duplicate resolved parts, and ambiguous workbook name/part mappings are
rejected. Normalized cells must be unique per worksheet. All sheet
resolution, XML editability, and merged-target checks complete before
mutation. The existing single-sheet entry point delegates to this shared
engine while retaining its result shape. Multi-sheet results return
`sheets` in request order with canonical `sheet` names, normalized
`cells`, per-sheet `formulaCount`, and total `formulaCount`, never
contents.

Each cell is one explicit unmerged A1 address. The formula starts with
`=`, has a nonblank body, contains XML-safe characters without CR, and
is at most 8,192 UTF-16 code units; extra object keys are rejected.
Optional `dry_run` validates without writing. The target's old formula
or value and cache are removed without returning their contents. Other
formula caches remain unchanged and may be stale. The workbook requests
automatic full recalculation on open once per operation, but no formula
is evaluated and recalculation is not guaranteed. Formula text is not
semantically validated and may cause unsafe behavior, including external
references, when opened in a spreadsheet application; review untrusted
input and output before opening.

`xlsx_recalculate: true` computes cached formula results with headless
LibreOffice. The engine copies the input to a temporary directory and
converts it under a temporary profile that sets `OOXMLRecalcMode` to
always recalculate. The converted workbook is read only for each formula
cell's `t` and `v`; those are copied into the original worksheet XML,
which is validated to keep formula text and cell sets identical before
atomic publication. External-link parts are refused. Dry runs compute
and validate without publishing. With zero formula cells, `written` is
false and the output is untouched even without a dry run.

Formula edits discard the conventional `xl/calcChain.xml` calculation
order cache, its unique workbook relationship, and its content-type
override before mutation. The chain XML must parse; metadata must be
flat, default-namespace package XML. Orphaned, nonstandard, ambiguously
linked chains and chain relationships are rejected. Removal runs in
memory during dry runs too; `changedParts` includes the deleted chain
and reserialized metadata. No dependent cell caches are cleared and
chain removal does not perform calculation.

Formula editing rejects signed packages, shared, array, and data-table
formulas, unsupported extension or formula metadata, ambiguous sheet,
row, cell or relationship structures, and other unsupported structures.
Its checks apply across the workbook, including all worksheets resolved
through workbook relationships regardless of filename suffix.

XLSX image reads convert workbook print pages to a temporary PDF through
LibreOffice, then use the common PDF renderer to create numbered PNG
files. They do not select a sheet; `first_page` and `last_page` may
select resulting print pages. The temporary PDF is removed and is not an
exported artifact.

Formula batches remove every target cache and validate every resulting
formula and cache removal in memory and in the temporary package before
one atomic publication after one source load. Only the selected
worksheets and, when its recalculation flags change, the workbook part
are reserialized, plus package metadata when removing a calculation
chain; every other retained part is preserved byte-for-byte at the
content level. Non-target cells in selected worksheets retain their
content under the same conservative XML restrictions as single-cell
edits.

XLSX writes and patches run through the file mutation queue, validate a
package staged in a private sibling directory, and rename it only after
successful validation. Queue setup failures report a path-free error.
Dry runs parse all local inputs but return only structural operation
metadata.

## PPTX conversion and rendering

Pandoc converts PPTX to GFM Markdown for reads and searches. GFM
Markdown converts to PPTX for writes; an optional reference PPTX
supplies the presentation template. PPTX extraction is semantic and
lossy rather than a round-trip representation of slide layout,
animation, themes, or every object.

PPTX image reads convert the presentation to PDF through LibreOffice,
then use the common PDF renderer to create numbered PNG page images.
Ranges are 1-based and inclusive in the converted PDF, where page
numbers can differ from original slide indices if hidden slides are
omitted. Final PPTX PDF export also uses LibreOffice; Pandoc/Weavon
semantic conversion does not render slides. There is no DeckCraft route.

## PPTX OOXML

PPTX inspection reports slide dimensions in EMUs, slide count, and
common core metadata. Patches support slide dimensions, common core
metadata, and text replacement within slide text paragraphs.
Replacements can target one slide or all slides and can span DrawingML
text runs; replacement text inherits the first matched run's formatting.
Edited XML parts are reserialized, while untouched package parts are
preserved at the part content level.

## DOCX text and generation

Pandoc converts DOCX to Pandoc Markdown with smart typography disabled
for reads and searches. `track_changes` selects `accept` (default),
`reject`, or `all`; the latter includes review spans and comments.
Search examines the full bounded extraction, then returns bounded match
text plus a match count rather than duplicating full matches. DOCX
generation also uses Pandoc Markdown, preserving supported native review
spans instead of treating them as literal GFM text. PPTX remains GFM. A
reference DOCX supplies template defaults, not lossless recovery of
original Word layout, comment threads, or every revision type.

Pandoc writes into a private sibling directory. After ZIP/OOXML
validation the file is restricted to owner-only permissions on POSIX and
renamed to the requested output. Conversion errors suppress Pandoc
diagnostics, which can include local paths or source content.

## DOCX OOXML

`fflate` reads and writes ZIP packages. `fast-xml-parser` handles the
small set of XML parts needed by the supported patches. DOCX parsing and
serialization preserve child order, literal text, whitespace, comments,
and CDATA without numeric coercion. XML is checked for well-formedness
before the parsed representation is accepted.

Inspection and mutation match XML names by local name and preserve or
derive the document's namespace prefix when writing Word attributes.
This supports ordinary alternate-prefix documents but is not a general
namespace-normalizing OOXML engine.

Page dimensions and margins use OOXML twips (twentieths of a point). The
current patch surface covers:

- first-section page size and orientation;
- first-section margins;
- line numbering modes `off`, `continuous`, `newPage`, and `newSection`;
- page-number start and format;
- common core metadata;
- `clearCoreMetadata`, which clears common core metadata only.

Orientation-only changes keep page dimensions consistent. Untouched ZIP
package parts remain content-identical. Edited XML parts are
reserialized, so lexical XML details inside those parts may change.

## DOCX template layout and composition

`docx-package.ts` contains namespace-aware, preserve-order XML/package
helpers shared by the two new restricted editors. It retains literal
text, comments and CDATA, rejects DTDs, invalid UTF-8/XML characters,
unknown entities, macros and signatures, and validates internal
relationship targets. Numeric references are explicitly enabled and
checked; literal XML line endings/attribute whitespace are normalized
before decoding. Serialization escapes CR text and attribute whitespace
while keeping structural indentation literal. No new dependencies are
required. Untouched parts remain byte-identical; this is not an OOXML
schema validator. Default namespaces are reused for new package metadata
entries because the real LibreOffice integration rejected equivalent
prefixed entries.

`docx-layout.ts` supplies indexed structure reads and `docx_layout`
patches, separate from the existing first-section patch API. Reads
select one document/header/footer part, expose section/header/footer
reference types, and paginate byte-bounded paragraph excerpts and
explicit properties. They show `docDefaults`, not resolved effective
formatting. Table indexes exclude nested tables; paragraph indexes
include table and image-only paragraphs, but exclude math, drawings and
embedded text-box contents. Read and write use the same coordinate
traversal.

Explicit paragraph rules cover typography, spacing, indents, alignment,
keep chains and page breaks. Properties are inserted in OOXML sequence;
conflicting automatic/character-unit indents are removed when overriding
the corresponding twip property. Text runs and paragraph marks receive
font/size edits, never math or text boxes. Header/footer parts can be
selected explicitly. Row cloning preserves cell layout and gridSpan,
uses original coordinates, removes paragraph identities, and requires a
keep/clear-text policy. Unsafe merges, fields, references, drawings,
unique identities and nested tables are refused. Optional labels replace
only the first cell's text; other cells retain formatting under the
selected content policy. DrawingML picture extents are bounded by both
dimensions without upscaling; VML is preserved, not resized. Paragraph
rules precede cloning.

`docx-compose.ts` retains shell elements before an exact unique
paragraph anchor and the final section, replacing the entire suffix with
selected donor paragraphs/tables. Inherited namespace bindings travel
with imported subtrees. Only required styles and their dependency
closure are imported under fresh IDs; an imported base materializes
donor defaults without changing shell defaults. Ordinary numbering,
internal image parts, package content types, supported external
hyperlinks, drawing IDs and bookmarks are remapped. Shell header/footer,
VML, image and other retained part contents are unchanged. Ambiguous
used styles, differing referenced themes, unsupported relationships,
fields/notes/revisions, donor VML and unsafe section/range boundaries
fail before publication. Removed main-body text is not kept as hidden
markup, but old ancillary parts remain: this is not sanitization.

Both editors validate before atomic sibling-file publication and support
dry runs. Layout supports intentional same-path replacement; composition
always rejects output aliases to either input. Composition reports
shell/donor hashes and dependency counts, optionally checks an expected
shell hash, and rechecks both inputs before publication; those checks
are not a lock. None of these checks proves pagination. Repository tests
use only synthetic preservation and safety fixtures; private documents,
their contents and identifying paths must never be added to the
repository.

## Final PDF export

Only `format=pdf, action=export` accepts `export_backend`. DOCX uses the
headless `wordcraft-cli` by default, or when `wordcraft` is explicitly
selected. WordCraft requires `wordcraft_review`: `clean` omits printed
markup, `markup` passes `--markup` to request printed comments and
tracked changes. An unspecified review choice fails if WordCraft is
selected; ask about an unclear choice only when WordCraft is needed.
Clean is not sanitization; inspect before sharing. Explicit
`libreoffice` does not accept `wordcraft_review`, while a review request
prevents automatic LibreOffice fallback.

XLSX defaults to `gridcraft-cli`; explicit `libreoffice` bypasses
GridCraft. PPTX PDF export, Office image reads and XLSX recalculation
use LibreOffice. `office-export.ts` calls `--version` before staging to
identify the actual renderer. Only a missing executable on POSIX can
trigger fallback, and only without an explicit renderer or DOCX review
request. A `PATH` lookup in the same working directory distinguishes a
missing CLI from a present script with a missing interpreter. Failed
probes after launch and conversion failures do not switch renderers.
XLSX results report `backendSelection`: `default`, `explicit`, or
`missing-gridcraft`. DOCX has no separate fallback marker.

All backends copy the source to a private staging directory under a
neutral name. LibreOffice uses an isolated profile. WordCraft receives
`--strict` without a password or a field-update flag. Strict mode
refuses reported missing glyphs or missing/undecodable pictures; it
cannot establish fidelity.

`xlsx-print.ts` extracts only `xl/workbook.xml` for its print-area
check, using the existing ZIP and XML parsers. It allows up to one
sheet-qualified absolute A1 area per local sheet index. It refuses
commas, including within quoted sheet names, because GridCraft 0.20.0
splits at the first comma and silently omits later disjoint areas.
GridCraft then runs `file.open` and `file.exportPdf` with
`sheets: "all"` to target the visible worksheets. Import warnings cause
failure, not fallback. There is no print-plan or coverage validation.

The staged PDF must load and have at least one page before atomic
publication by rename from a private sibling directory. WordCraft and
XLSX PDFs are limited to 128 MiB for validation. XLSX PDF parsing runs
in a child to capture parser logs; those logs and backend diagnostics
are not returned. Cancellation is checked before publication. Cleanup is
attempted on all exits, with a path-free warning if it fails. Results
give output path, page count, backend name/version, warnings, and
`wordcraftReview` for WordCraft, not document contents or images.

Neither basic PDF validation nor a page count establishes Microsoft
Office fidelity, pagination quality, or content coverage. Both XLSX
renderers can recalculate formulas; LibreOffice can print hidden sheets,
and visible data can disclose hidden information. Export is not
sanitization or a sandbox. Use trusted local files and executables and
inspect PDFs locally before sharing.

## DOCX tracked replacement

For suitable tracked text edits in near-final DOCX files where fidelity
and preserving unrelated package parts matter, prompt guidance prefers
this route over conversion round-trips. It is not a renderer or general
editor, does not support untracked edits, and does not guarantee Word
fidelity.

A DOCX patch takes exactly one of `patches`, `docx_layout` and
`tracked_replace`. Tracked replacement requires `path`, a distinct
`output` (an existing one is replaced on success), and an object with
nonempty string `old`, string `new` (empty deletes), nonempty string
`author`, and optional `expected_sha256` (64 lowercase hex digits).
Extra object keys, `view`, and `dry_run` are rejected.

This path uses a separately installed `docxquisite` executable on
`PATH`; pi-filler does not install or download it. It probes protocol v1
for `replace_tracked` before attempting replacement. It hashes the
input, compares an optional expected hash, and sends the computed hash
with the request for toolkit freshness checks. The final freshness check
is not a lock. The toolkit publishes a new output via a hard link,
requiring filesystem support. Pi-filler verifies the returned source
hash and independently hashes the regular output file against the
returned output hash; success returns only the output path and both
hashes.

Requests are JSON on stdin rather than command-line arguments, with a 1
MiB request limit, 30-second timeout, and 64 KiB output buffer. Text and
author remain sensitive in memory and pipes; results suppress them and
toolkit diagnostics. Protect output files as well. A replacement
transport, subprocess, or protocol failure may leave an unknown output;
inspect it before retrying. No automatic retry or cleanup is performed.
A failed capability probe attempts no replacement.

The literal match must be unique and contained in one run in a simple
main-document paragraph or table. Basic existing revisions and
unthreaded comments may survive outside the target paragraph only under
strict structural checks and without an enclosing comment range.
Threaded comments, complex revisions, fields, other stories, cross-run
matches, signed packages, and other unsupported structures are rejected.
This path does not accept or reject revisions or edit comments.
Structural checks do not establish Word behavior or visual fidelity;
inspect a copy in the target application.

## DOCX review inspection

Review reads resolve comments and legacy extended-comment parts through
main-document relationships, with conventional filenames as fallback.
They expose paginated IDs, bounded text/author/date fields,
main-document range or point-anchor context, and matched legacy
resolution/reply metadata. Ranges include all revision text; missing or
unmatched anchors are explicit. This is read-only and does not accept
revisions, resolve comments, or promise complete modern thread support.

`review_offset` defaults to 0; `review_limit` defaults to 20 and caps at
50. A 24 KB serialized-record budget may shorten a page; `nextOffset`
points to its first unreturned comment. Text/excerpts have truncation
flags and code-point limits of 1,000/200. Tool details retain only
counts and the continuation offset, not duplicate comment bodies.

## Validation

DOCX inspection and mutations validate required package parts and parse
every XML and relationship part. XLSX operations validate workbook
metadata, worksheets, styles when used, and all package relationships.
Internal targets from every `.rels` part must resolve to an existing
package part.

Ordinary DOCX patches reject empty requests and incompatible line-number
settings and are validated against the requested resulting formatting.
Office writes and ordinary patches use private sibling directories and
atomic renames. Published files have owner-only permissions on POSIX.
Tracked replacement follows the separate toolkit and hash checks above.
In-place publication requires explicit `overwrite_original`.

## Scope boundary

PPTX support does not promise arbitrary XML editing, preservation of
every PowerPoint feature, or automatic layout repair. It does not
manipulate charts, SmartArt, animations, transitions, notes, masters,
themes, or embedded objects except by preserving untouched package
parts.

The project is not a general office suite, broad PDF toolkit, complete
DOCX anonymizer, or spreadsheet programming environment. XLSX support
does not extract arbitrary content, evaluate or automatically generate
formulas, or manipulate charts, pivots, macros, comments, named ranges,
data validation, tables, external data, or conditional formatting.
Existing unsupported package parts are preserved where possible. New
OOXML features should be driven by real document fixtures rather than
speculative coverage.
