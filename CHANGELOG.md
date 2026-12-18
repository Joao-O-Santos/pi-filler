# Changelog

## Unreleased

## 0.8.1 --- 2026-12-18

### Changed

- Simplify the `filler` prompt and clarify the schema and documentation:
  explicit Office read views, literal DOCX/PPTX search, output and
  dry-run rules, DOCX layout limits, and local XLSX processing. Document
  requests and runtime behavior are unchanged from 0.8.0.
- If upgrading from 0.7.x or earlier, replace `view=image` with a
  separate local PDF viewer. Omit `view` for PDF text; for Office
  visuals, export to a distinct `.pdf` first and treat the persistent
  output as sensitive. This migration was introduced in 0.8.0.

### CI

- The GitLab tag publish job waits for all three verification jobs
  (`verify`, `verify-wordcraft`, and `verify-gridcraft`) without
  repeating verification. The job has a 10-minute timeout and publishes
  to npm with provenance after checking the tag against the version.

## 0.8.0 --- 2026-12-18

### Added

- Page-aware PDF text reads with LiteParse. Reads preserve physical page
  numbers and boundaries and default to all pages. A `.pdf` path alone
  reads text; add `query` to search. Explicit selectors and page ranges
  remain supported.
- Opt-in English OCR for PDF text reads and searches using LiteParse
  Tesseract and existing local language data. OCR is off by default.
- Strict WordCraft DOCX-to-PDF export with required clean/markup
  visibility. DOCX now prefers WordCraft; automatic fallback to
  LibreOffice is silent only if the CLI is confirmed missing and no
  review mode is requested. Explicit backend choices and probe or
  conversion failures never switch renderers.
- GridCraft XLSX-to-PDF export by default, with explicit backend
  selection and LibreOffice fallback only for a missing CLI on POSIX.
  Reject disjoint print areas, which GridCraft can silently truncate.
  Export validates the PDF, not the print coverage, and reports the
  actual renderer without workbook contents or diagnostics. PPTX PDF
  export and XLSX recalculation remain on LibreOffice.

### Changed

- PDF search now uses LiteParse's extracted text and no longer requires
  pdfgrep. Patterns use Unicode JavaScript regex syntax; use
  `literal: true` for exact strings. Counts cover every matching line in
  the selected pages even when excerpts are truncated.
- New PDF highlights use approximate LiteParse native-text word boxes
  instead of `pdftotext`. Phrases can cross lines; placement is not
  guaranteed. Unusable geometry is rejected. LiteParse is also used in
  Office integration tests.
- Use ordinary temporary copies for Office PDF export and a targeted
  XLSX print-area check instead of ZIP repacking and print-plan
  validation. Preserve atomic publication and report cleanup failures.
- Prefer native tracked replacement for supported near-final DOCX edits
  rather than round-tripping through Markdown.

### Fixed

- Reject PDF comment outputs that alias the source. Keep Word and
  spreadsheet output publication transactional and suppress local paths
  and LibreOffice diagnostics on output-queue or recalculation errors.
- Mark truncated DOCX and PPTX search excerpts while retaining total
  match counts.

### Removed

- Breaking: `view=image` and page PNG output are gone for PDF and
  Office. PDF reads still default to LiteParse text. For visual
  inspection, use a separate local PDF viewer; explicitly export Office
  files to a distinct `.pdf` first. The export persists, may contain
  sensitive content, and uses backend-dependent pagination. A separate
  Chromium web screenshot tool is not provided by pi-filler.

## 0.7.0 --- 2026-12-10

### Added

- Restricted DOCX cover/body composition with input hashes, exact
  paragraph anchors, dependency remapping and transactional refusal of
  unsupported structures.
- Indexed, bounded explicit DOCX layout audits, including header/footer
  part discovery, and story-scoped typography, spacing, keep-chain and
  page-break rules. Safe row clones preserve gridSpan and cell
  formatting; DrawingML images can be bounded in both dimensions without
  upscaling.
- Explicit Office-to-PDF export with backend/version, validated page
  count, isolated temporary profiles and atomic output replacement.
- Synthetic preservation/adversarial tests. Private documents, their
  contents and identifying paths are excluded from repository fixtures.
  No Microsoft Word equivalence, effective-style resolution or automatic
  orphan detection is claimed.

## 0.6.0 --- 2026-11-14

### Changed

- PDF comment listing and editing now cover supported existing comments
  from other PDF applications. Foreign names, nameless annotations, and
  duplicate names receive content-bound IDs; effective ID collisions
  fail closed. Indirect strings and supported rich-text streams are
  resolved; unsupported rich-text stream objects are rejected. Replies
  can be listed and edited, and rich formatting is removed when plain
  comment text is replaced. FreeText edits discard cached appearances to
  prevent stale visible text; viewers may regenerate a default.

## 0.5.1 --- 2026-11-13

### Changed

- Remove explicit `any` types from XLSX formula safety tests.

## 0.5.0 --- 2026-11-13

### Added

- `overwrite_original: true` lets DOCX patches (`patches` or
  `tracked_replace`), PPTX patches, XLSX patches, XLSX writes and XLSX
  recalculation replace the source file itself on successful
  publication. Without it, an output equal to the input is still
  refused. Existing distinct outputs are now replaced on success for
  every operation; tracked replacement forwards the choice to
  docxquisite, which no longer refuses an existing output.
- `pdf_comments` adds 1--100 highlight comments to existing PDF text via
  `format: pdf, action: patch`. Each item names a page, an exact phrase
  that must match once, a comment, and an author; all items validate
  before one atomic output. Uses `@cantoo/pdf-lib` (MIT). Dry runs
  validate without writing; rotated pages and signature fields are
  refused.
- `pdf_comment_edits` replaces the text of comments this tool created,
  identified by the ids returned from `pdf_comments`; unknown or foreign
  ids fail the call. `view: comments` lists only this tool's comments.
- `xlsx_recalculate: true` recomputes cached formula results with
  headless LibreOffice (forced recalculation on load via a temporary
  profile) and writes only those cached values, preserving formulas,
  inputs and unrelated parts. Supports numeric, text, boolean and error
  results across worksheets; refuses external links; dry runs validate
  without publishing. Results are LibreOffice results, not Excel
  results.
- Atomic multi-worksheet formula batches via `xlsx_formula_sheets`,
  using the existing formula engine with one source load and one output
  publication. Supports 1--1,000 total targets, case-insensitive formula
  worksheet resolution, duplicate resolved-part rejection, per-sheet
  counts, and dry runs. Existing single-sheet calls, privacy, package
  guards, and untouched-part preservation remain supported.
- Atomic explicit XLSX formula batches via `xlsx_formulas`, sharing the
  single-cell path. Supports 1--1,000 unique case-normalized targets on
  one sheet, creates absent cells, replaces values/formulas, removes
  target caches, and requests recalculation once. All targets validate
  before publication; dry runs preserve output. Existing conservative
  workbook restrictions and privacy boundaries remain.
- Restricted single-cell XLSX formula patches via `xlsx_formula`, with
  dry runs, package guards, target cache removal, and recalculation
  requests without formula evaluation. Other formula caches may be
  stale; supplied formulas are visible to the agent and may be unsafe on
  opening.
- Optional DOCX tracked replacement through a separately installed
  `docxquisite` executable, with a versioned stdin protocol, source and
  output fingerprint checks, conservative error handling, and
  independent synthetic integration tests.

## 0.4.0 --- 2026-11-05

### Added

- Bounded read-only DOCX review inspection with comment text, main-body
  anchors, legacy resolution/reply metadata, and pagination.

### Changed

- Use Pandoc Markdown with smart typography disabled for DOCX
  conversion, preserving supported review spans and anchored comments.
  Keep PPTX conversion on GFM.
- Expose `track_changes: accept | reject | all` for DOCX text reads and
  searches; default to the accepted view.

### Fixed

- Use native TypeBox enums to preserve input typing and optional fields
  with current Pi releases. Check enum types at compile time and verify
  provider-compatible schema shapes at runtime.
- Test public DOCX/PPTX conversion routes, reference forwarding, and
  preservation of source files and prior outputs on conversion failure.
- Retry transient Pandoc release-request failures up to three times,
  fail immediately on client/rate-limit errors, and clean private
  installer temporary files on success or failure.
- Leave Markdown formatting to the repository formatter when using
  current Biome releases.
- Isolate DOCX, PPTX, and XLSX LibreOffice conversions in per-call
  temporary profiles; clean profiles on success, failure, and abort.
- Preserve DOCX child order, whitespace, numeric-looking text, and
  mixed-content markup during page, margin, numbering, and metadata
  patches. Add whole-document preservation regression fixtures.

## 0.3.0 --- 2026-09-14

### Added

- Pandoc-backed PPTX text extraction, GFM generation, and slide
  rendering through LibreOffice and Poppler.
- Narrow transactional PPTX OOXML patches for slide dimensions, core
  metadata, and text replacement across formatted runs.

### Changed

- Extend the model-facing filler operation matrix with PPTX reads,
  searches, writes, patches, and image rendering.

## 0.2.0 --- 2026-09-14

### Added

- PDF text extraction with layout preservation and page ranges.
- Page-aware PDF search with literal and regular-expression modes.
- Selected-page PDF rendering to PNG.
- DOCX text extraction and search through Pandoc.
- Transactional DOCX generation with optional reference documents.
- DOCX formatting inspection for submission-relevant properties.
- Conservative first-section OOXML patching with dry-run support.
- Relationship and generated-DOCX validation.
- Deterministic regression tests for command limits and document
  operations.
- Structural-only XLSX inspection without spreadsheet-content output.
- Transactional CSV-to-XLSX template filling in text and automatic
  primitive modes.
- Formula-cell protection for XLSX destinations.
- Narrow XLSX style, column-width, and row-height patches with dry-run
  support.
- Privacy regression fixtures covering workbook cells, formulas,
  comments, and CSV fields.
- CSV-to-XLSX ordinal and exact-header column maps with duplicate and
  invalid-map validation.
- Merged-range protection for mapped XLSX writes.
- Bounded content-free XLSX merged and hidden-layout metadata.
- XLSX print-page rendering to PNG through optional LibreOffice.

### Changed

- Clarify installation, operation selection, path roles, defaults,
  units, privacy boundaries, and release behavior in user and
  architecture documentation.
- Expand the model-facing schema and prompt guidance so valid
  format/action/view combinations can be selected without trial calls.
- Treat package-owned tool prompt guidance as the integration boundary
  for `pi-filler`; no separate Pi Sych skill or package registry entry
  is required.
- Clarify that deterministic XLSX filling and formatting should remain
  local when model inspection of spreadsheet contents is unnecessary.
- Clarify model-facing page ranges, A1 spreadsheet addresses, image
  output roles, dry-run semantics, defaults, result truncation, and the
  XLSX privacy boundary.
- Search DOCX against the full extraction before truncating results.
- Bound search tool details to match counts and truncation metadata
  instead of duplicating full match arrays.
- Use Node.js `execFile` for bounded command execution, cancellation,
  and finite timeouts.
- Force-terminate timed-out commands so a child ignoring `SIGTERM`
  cannot outlive the configured timeout.
- Honor PDF page ranges during search and use pdfgrep's native
  fixed-string mode for literal queries.
- Reject malformed pdfgrep output instead of assigning synthetic page
  numbers.
- Preserve prior PDF render outputs when a replacement render fails.
- Reject unsupported views, operation-irrelevant parameters, unknown
  parameters, and empty paths instead of silently accepting them.
- Resolve helper input paths consistently before invoking external
  commands.
- Validate XML syntax instead of relying on tolerant parsing.
- Reject empty DOCX patch requests and incompatible line-number
  settings.
- Keep page dimensions consistent when orientation alone is changed.
- Treat omitted page orientation as OOXML's portrait default.
- Count inserted and deleted revision markers in common WordprocessingML
  content parts, including headers, footers, footnotes, and endnotes.
- Preserve attributes on core-metadata elements when their text changes.
- Standardize line-number restart modes on OOXML values.
- Rename the misleading anonymization option to `clearCoreMetadata`.
- Make Word-attribute handling tolerant of alternate namespace prefixes.
- Remove stale PDF render outputs and sort generated pages numerically.
- Follow current releases for runtime dependencies.
- Check Markdown prose width directly instead of requiring a Pandoc
  round-trip to be byte-identical.
- Resolve worksheets through workbook relationships and preserve
  untouched XLSX package parts.
- Keep spreadsheet contents tool-local and return only structural XLSX
  metadata.

### Limitations

- DOCX patches affect the first section only.
- `clearCoreMetadata` does not remove comment authors, revision authors,
  or every possible identity-bearing property.
- The `trackedChanges` inspection count covers inserted/deleted revision
  markers in common content parts; it is not a count of every possible
  WordprocessingML revision type.
- Edited XML parts are reserialized and may differ lexically from their
  original representation.
- PDF writing and patching are not supported.
- XLSX support does not extract cell contents, calculate formulas, or
  manipulate charts, pivots, macros, comments, named ranges, tables,
  conditional formatting, or external data.
