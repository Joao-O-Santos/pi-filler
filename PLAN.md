# Pi-filler refactor plan

Status: implementation started; the sequence below remains guidance, not
a checklist of completed work.

## Objective

Make pi-filler a thin, deterministic document adapter for Pi, not a
general Office suite or a document-processing engine. Optimize the
interface for short-lived agents and the academic/review workflows that
motivated the package. Prefer replacing redundant implementations to
maintaining parallel backends. Breaking changes are acceptable with an
appropriate pre-1.0 version increment and clear migration notes.

The current implementation is described in ARCHITECTURE.md and
PROJECT.md. This plan distinguishes that implementation from the
remaining intended changes.

## Architecture

Separate paginated viewing from native document operations. A viewing
representation is never the input to an edit of an existing document.
PDF is the common intermediate for viewing; do not reconstruct an
original Office document from Markdown or PDF when asked to edit it.

``` mermaid
flowchart TD
    A["Pi: filler tool"] --> B["View (default)"]
    A --> C["Native inspect / edit / generate"]
    B --> D{"Already PDF?"}
    D -- Yes --> F["Original PDF"]
    D -- No --> E["Office renderer (default undecided)"]
    E --> G["Temporary PDF"]
    F --> H["LiteParse"]
    G --> H
    H --> I["Node.js: page-aware Markdown / search"]
    F --> O["Page images: renderer to be decided"]
    G --> O
    C --> J["Docxquisite: DOCX review"]
    C --> K["WordCraft / GridCraft / DeckCraft"]
    C --> L["PdfCraft: eventual PDF mutation"]
    C --> M["Weavon: new document generation"]
    C --> N["LibreOffice: recalculation / verification"]
```

### Unified viewing pipeline

- Infer the source format from the path; do not require the agent to
  redundantly specify it for an ordinary read.
- Pass original PDFs directly to LiteParse. For supported non-PDF
  documents, evaluate Weavon and LibreOffice for temporary PDF output.
  Weavon reflows documents; choose the default renderer on evidence, not
  an assumption of print fidelity. Verify XLSX support and allow an
  explicit alternative when needed.
- Use LiteParse for page-aware Markdown and spatial text data; evaluate
  it for page images against the existing renderer. Prefer its native
  Node.js interface if the required features and supported platforms are
  available; otherwise use its CLI.
- Return Markdown with explicit physical page boundaries. The pages in a
  generated PDF need only be consistent across reads, searches and image
  requests; exact Microsoft Word pagination is not a requirement for
  ordinary reading. Original journal PDFs retain their pagination.
- Return one provenance field, `pagination`, with values `original`,
  `weavon` or `libreoffice`. Do not duplicate it in a renderer field.
  Distinguish physical page indices from printed page labels where
  available; do not invent printed labels.
- Search extracted page text in Node.js, not serialized Markdown.
  Default to all pages. Preserve literal/regex and case handling,
  page-aware excerpts, match counts and result limits. Optional
  inclusive page ranges should use the same semantics as ordinary reads
  and images; no separate search infrastructure is needed.
- Keep image rendering explicit (including verification after edits).
  Read and image requests must refer to the same pagination backend and
  conversion settings. Prefer bounded page output over returning every
  image or raw geometry to the model.
- Keep OCR policy explicit and bounded; verify handling of scanned
  pages. Do not silently drop figures, table content or equations.
  Represent non-text material when supported and let the agent request
  the page image for uncertain extraction.
- Use operation-local temporary directories for intermediate PDFs and
  images, clean them on success, error and cancellation. Return text
  directly and images through Pi's image content interface when
  practical. Export persistent files only when explicitly requested. No
  persistent cache, daemon, database, registry or extra MCP server.

### Native operations

Preserving the sender's actual DOCX or XLSX is a higher priority than a
generic conversion round trip. Prefer narrow, inspectable mutations that
preserve unrelated OOXML parts. Word/Excel compatibility is a
best-effort goal, not a claim of certified equivalence.

| Backend | Intended responsibility |
|------------------------------------|------------------------------------|
| Docxquisite | DOCX inventory, review, comments, tracked changes and targeted edits |
| WordCraft | Broader native DOCX operations where preservation is verified |
| GridCraft | Native XLSX structure, targeted edits and potential formula evaluation |
| DeckCraft | Evaluate for bounded PPTX operations; no general slide editor |
| Weavon | Conversion and new document generation, replacing Pandoc where supported |
| LiteParse | PDF reading and spatial extraction; evaluate rendering |
| PdfCraft | Preferred eventual PDF mutation backend, subject to validation |
| LibreOffice | Alternate Office PDF rendering, recalculation and interoperability checks |

Docxquisite already exposes an agent protocol with inspection, comment
management, revision decisions, tracked editing and formatting
operations. Expand its existing adapter rather than duplicating those
algorithms. Respect its exact scope, source hashes and refusal behavior;
use the stdin JSON protocol for sensitive text. Keep unsupported modern
threads and complex revisions explicit.

Use ArtCraft tools via bounded local CLI calls (or a suitable native
interface if available). These are proposed integrations, not already
implemented in pi-filler. Check their actual round-trip behavior and
capabilities on synthetic fixtures before removing the corresponding
custom native code. Where they cannot safely perform a needed targeted
edit, keep the narrow existing implementation or explicitly defer the
operation. Do not silently rewrite an entire Office document as a
fallback. LibreOffice should normally render a copy, not save the
original document; retain isolated profiles and existing safe
recalculation semantics where appropriate.

XLSX print views cannot substitute for native sheet/cell inspection.
Preserve the current content-free structural and deterministic CSV
filling/formatting workflow. Explicit semantic content inspection
requires a deliberate request; do not automatically send spreadsheet
values, formulas, comments or CSV contents to the model just to fill or
format a template. Native review inspection is likewise distinct from a
rendered DOCX view.

PDF mutation currently uses `@cantoo/pdf-lib`; the user's preference is
an eventual move to PdfCraft, not retaining pdf-lib or imposing strict
matching as the long-term design. Evaluate PdfCraft's actual annotation
and preservation behavior before migrating. Current anchors use
exact-once native phrase matching and approximate LiteParse word boxes;
geometry and placement are not guaranteed. Keep ambiguity and
unsupported-structure refusals while this implementation remains.

## Proposed agent interface

These are illustrative calls, not an implemented schema. Use the
smallest flat TypeBox contract that makes valid calls discoverable in
one attempt. Infer format for reads/edits; new document generation may
need an explicit target or output extension.

``` typescript
filler({ path: "paper.pdf" })

filler({
    path: "manuscript.docx",
    first_page: 2,
    last_page: 4
})

filler({
    path: "paper.pdf",
    query: "statistical power"
})

filler({
    path: "manuscript.docx",
    view: "image",
    first_page: 3,
    last_page: 3,
    pagination: "libreoffice"
})

filler({
    path: "manuscript.docx",
    mode: "inspect",
    target: "comments"
})

filler({
    path: "manuscript.docx",
    mode: "edit",
    operation: "comment_edit",
    id: 12,
    text: "Revised comment.",
    output: "reviewed.docx"
})
```

Default mode is view. Native inspection and mutation are explicit; their
operation-specific arguments need not become a universal edit language.
Finalize the precise selector names, hashes, targets and required
parameters when implementing, including whether pagination is also the
request selector for Office conversion. Do not accept irrelevant fields
silently. Retain safe distinct-output defaults, explicit overwrite,
transactional publication, dry-run support where appropriate, and
bounded cancellation/errors. Verify the actual backend output before
publication.

Keep package-owned prompt guidance concise: default viewing, page
selection, native inspection before targeted editing, and local
spreadsheet transformations without unnecessary content exposure. Do not
add a Pi Sych skill or duplicate backend knowledge elsewhere.

## Implementation sequence

The PDF portion of step 2 has started: LiteParse handles PDF text reads
and search, with opt-in approximate English OCR, and native-text comment
anchors use approximate LiteParse geometry. `pdfgrep` is removed;
`pdftotext` is no longer used in production but remains in integration
tests. `pdftocairo` still renders pages. This is not yet a common
Office/PDF view pipeline. The LiteParse screenshot probe exposed crop,
forms and output-size limitations; investigate these before replacing
the renderer, rather than treating screenshots as equivalent.

1.  Probe current upstream Weavon, LiteParse and ArtCraft interfaces.
    Verify document-format support, license/distribution constraints,
    Node bindings, page selection, Markdown per-page extraction,
    geometry, screenshots and error/cancellation behavior. Measure
    cold-start and warm wall time, memory and output size on synthetic
    academic documents; do not assume advertised benchmarks apply.
2.  Implement the common view path and Node.js search. Compare on
    synthetic two-column articles, tables, figures, equations, scans,
    page labels and print layouts. Verify that search results and images
    refer to the same pagination. Make LibreOffice selectable and retain
    explicit PDF export. Retain pdftocairo until a replacement covers
    PDF and Office images with acceptable fidelity and size; pdftotext
    remains available for test checks. Replace Pandoc after
    generation/template tests pass.
3.  Expand Docxquisite integration to the supported native operations
    needed for manuscript review, including proofreading and editing
    comments without recreating the document.
4.  Evaluate WordCraft, GridCraft and DeckCraft against the existing
    preservation fixtures and remove overlapping custom code where
    justified. Preserve content-free XLSX workflows, cached formula
    semantics, composition and targeted edits that remain in scope.
5.  Simplify the public schema and update tests, package prompt
    guidance, README, ARCHITECTURE.md, PROJECT.md, CI dependencies and
    migration notes together. Remove obsolete helpers and tests for
    deliberately removed functionality; retain meaningful regression
    coverage. Regenerate the site and update SYNC.json when durable
    state is current.

## Acceptance and boundaries

- Ordinary read/search/image calls require no backend expertise.
- Original PDF page references are accurate; generated page references
  are internally consistent and identify the pagination source.
- Native edits preserve unrelated package parts, review data and
  worksheet content as promised. Failure leaves existing outputs intact.
- Test ambiguous anchors, comments, revisions, formulas, merged cells,
  malformed inputs, cancellation, limits, and temporary-file cleanup.
- Compare LibreOffice renderings where useful; no installed Microsoft
  Word is assumed and no claim of bug-for-bug equivalence is made.
- Use synthetic fixtures only in the repository. Private end-to-end
  inputs and derived artifacts stay outside it.
- Run make verify and make site; record only checks actually performed.
  Track current upstream releases per AGENTS.md. Do not tag, publish or
  release without explicit instruction.

This plan records direction and remaining work; it does not by itself
authorize new dependencies or a release.
