# Pi-filler refactor plan

Keep pi-filler a thin, deterministic document adapter for Pi, not a full
Office suite. See PROJECT.md and ARCHITECTURE.md for implemented
behavior. The proposals below are remaining work, not authorization for
new dependencies or a release.

## Viewing and editing

Original PDF paths default to page-aware LiteParse text or search, with
explicit opt-in OCR. Do not add a page image renderer or browser
integration. For visual inspection of Office documents, explicitly
export to a distinct PDF first. The output persists and is sensitive;
backend and print settings affect pagination and visibility. A separate
local PDF viewer can inspect it. If using a separate Chromium web
screenshot tool, verify availability and that the intended PDF page is
fully loaded. Do not assume either from a successful export.

Keep semantic DOCX/PPTX extraction and native inspections separate from
paginated views. Use the original document, not a conversion to Markdown
or PDF, for targeted edits. Preserve content-free XLSX structure, CSV
filling and formatting; only inspect document contents when the task
needs them.

## Remaining work

1.  Evaluate supported Docxquisite native review operations for
    manuscript work before replacing or expanding existing DOCX routes.
    Respect its source hashes, refusal behavior, and stdin protocol for
    sensitive text. Keep unsupported modern threads and complex
    revisions explicit.
2.  Evaluate WordCraft, GridCraft, DeckCraft and Weavon on synthetic
    preservation and generation fixtures. Replace overlapping custom
    paths only where upstream behavior is verified; keep bounded native
    edits and avoid whole-document conversion as a fallback. Revisit
    GridCraft cache recalculation only once it can prove fresh, faithful
    results (see PROJECT.md).
3.  Evaluate PdfCraft as an eventual replacement for `@cantoo/pdf-lib`.
    Verify annotation behavior and preservation before migrating. Retain
    current ambiguity and unsupported-structure refusals until replaced.
4.  Keep the tool schema, prompt, tests, and docs synchronized as each
    change lands. Use synthetic fixtures, run `make verify` and
    `make site`, and update SYNC.json once durable files are current.
