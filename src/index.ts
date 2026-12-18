import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { basename, dirname, extname, join, resolve, sep } from "node:path";
import { pathToFileURL } from "node:url";
import type { ExtensionAPI, ExtensionContext } from "@earendil-works/pi-coding-agent";
import { withFileMutationQueue as queueFileMutation } from "@earendil-works/pi-coding-agent";
import { type Static, Type } from "typebox";
import { type DocxPatchSet, inspectDocx, inspectDocxReview, patchDocx } from "./docx.js";
import { composeDocx, docxComposeSchema } from "./docx-compose.js";
import { docxLayoutSchema, inspectDocxLayout, patchDocxLayout } from "./docx-layout.js";
import { exportOfficePdf } from "./office-export.js";
import {
	readDocxText,
	readPptxText,
	searchDocx,
	searchPptx,
	writeDocx,
	writePptx,
} from "./pandoc.js";
import { readPdfText, renderPdfPages, searchPdf } from "./pdf.js";
import { annotatePdf, listPdfComments, type PdfComment } from "./pdf-annotate.js";
import { inspectPptx, type PptxPatchSet, patchPptx } from "./pptx.js";
import { commandError, runCommand } from "./process.js";
import { replaceTracked, validateTrackedReplacement } from "./tracked-replace.js";
import {
	fillXlsxFromCsv,
	inspectXlsxStructure,
	patchXlsx,
	patchXlsxFormula,
	patchXlsxFormulaSheets,
	recalculateXlsx,
	validateXlsxFormula,
	validateXlsxFormulaSheets,
	validateXlsxFormulas,
	type XlsxPatchSet,
} from "./xlsx.js";

const coreMetadataSchema = Type.Object(
	{
		title: Type.Optional(Type.String()),
		subject: Type.Optional(Type.String()),
		creator: Type.Optional(Type.String()),
		keywords: Type.Optional(Type.String()),
		description: Type.Optional(Type.String()),
		lastModifiedBy: Type.Optional(Type.String()),
	},
	{
		additionalProperties: false,
		description: "Common docProps/core.xml metadata fields",
		minProperties: 1,
	},
);

const docxPatchesSchema = Type.Object(
	{
		page: Type.Optional(
			Type.Object(
				{
					width: Type.Optional(
						Type.Integer({ description: "Page width in twips (1/20 point)", minimum: 1 }),
					),
					height: Type.Optional(
						Type.Integer({ description: "Page height in twips (1/20 point)", minimum: 1 }),
					),
					orientation: Type.Optional(Type.Enum(["portrait", "landscape"], { type: "string" })),
				},
				{
					additionalProperties: false,
					description: "First-section page size and orientation",
					minProperties: 1,
				},
			),
		),
		margins: Type.Optional(
			Type.Object(
				{
					top: Type.Optional(Type.Integer()),
					bottom: Type.Optional(Type.Integer()),
					left: Type.Optional(Type.Integer()),
					right: Type.Optional(Type.Integer()),
					header: Type.Optional(Type.Integer()),
					footer: Type.Optional(Type.Integer()),
					gutter: Type.Optional(Type.Integer()),
				},
				{
					additionalProperties: false,
					description: "First-section margins in twips (1/20 point)",
					minProperties: 1,
				},
			),
		),
		lineNumbering: Type.Optional(
			Type.Object(
				{
					mode: Type.Optional(
						Type.Enum(["off", "continuous", "newPage", "newSection"], { type: "string" }),
					),
					start: Type.Optional(Type.Integer({ description: "Starting line number", minimum: 0 })),
					count_by: Type.Optional(Type.Integer({ description: "Numbering interval", minimum: 1 })),
				},
				{
					additionalProperties: false,
					description: "First-section line numbering",
					minProperties: 1,
				},
			),
		),
		pageNumbering: Type.Optional(
			Type.Object(
				{
					start: Type.Optional(Type.Integer({ description: "Starting page number", minimum: 0 })),
					format: Type.Optional(
						Type.String({
							description: "Word numbering format, such as decimal or upperRoman",
							minLength: 1,
						}),
					),
				},
				{
					additionalProperties: false,
					description: "First-section page numbering",
					minProperties: 1,
				},
			),
		),
		metadata: Type.Optional(coreMetadataSchema),
		clearCoreMetadata: Type.Optional(
			Type.Boolean({
				description: "Clear common fields in docProps/core.xml; not comment or revision authors",
			}),
		),
	},
	{
		additionalProperties: false,
		description: "DOCX changes for action=patch; first-section settings use OOXML units",
		minProperties: 1,
	},
);

const pptxPatchesSchema = Type.Object(
	{
		slideSize: Type.Optional(
			Type.Object(
				{
					width: Type.Optional(Type.Integer({ description: "Slide width in EMUs", minimum: 1 })),
					height: Type.Optional(Type.Integer({ description: "Slide height in EMUs", minimum: 1 })),
				},
				{
					additionalProperties: false,
					description: "Presentation slide size in EMUs",
					minProperties: 1,
				},
			),
		),
		metadata: Type.Optional(coreMetadataSchema),
		replaceText: Type.Optional(
			Type.Array(
				Type.Object(
					{
						find: Type.String({
							description: "Text to find within a slide text paragraph",
							minLength: 1,
						}),
						replace: Type.String({ description: "Replacement text; may be empty" }),
						slide: Type.Optional(
							Type.Integer({
								description: "1-based slide number; omit for all slides",
								minimum: 1,
							}),
						),
					},
					{ additionalProperties: false, minProperties: 2 },
				),
				{ minItems: 1, description: "Targeted text replacements in slide text" },
			),
		),
		clearCoreMetadata: Type.Optional(
			Type.Boolean({ description: "Clear common core metadata fields" }),
		),
	},
	{
		additionalProperties: false,
		description: "PPTX slide, metadata, and targeted text changes for action=patch",
		minProperties: 1,
	},
);

const xlsxPatchesSchema = Type.Object(
	{
		font: Type.Optional(
			Type.Object(
				{
					bold: Type.Optional(Type.Boolean()),
					italic: Type.Optional(Type.Boolean()),
					size: Type.Optional(
						Type.Number({ description: "Font size in points", exclusiveMinimum: 0 }),
					),
				},
				{ additionalProperties: false, description: "Font changes", minProperties: 1 },
			),
		),
		fill: Type.Optional(
			Type.String({
				description: "Six hexadecimal RGB digits, without # or alpha",
				pattern: "^[0-9A-Fa-f]{6}$",
			}),
		),
		alignment: Type.Optional(
			Type.Object(
				{
					horizontal: Type.Optional(Type.Enum(["left", "center", "right"], { type: "string" })),
					vertical: Type.Optional(Type.Enum(["top", "center", "bottom"], { type: "string" })),
					wrap_text: Type.Optional(Type.Boolean()),
				},
				{ additionalProperties: false, description: "Cell alignment changes", minProperties: 1 },
			),
		),
		number_format: Type.Optional(
			Type.String({ description: "Excel number-format code", minLength: 1 }),
		),
		border: Type.Optional(
			Type.Object(
				{ style: Type.Optional(Type.Enum(["thin", "medium", "thick"], { type: "string" })) },
				{ additionalProperties: false, minProperties: 1 },
			),
		),
		column_width: Type.Optional(
			Type.Number({
				description: "Column width in Excel character-width units",
				exclusiveMinimum: 0,
				maximum: 255,
			}),
		),
		row_height: Type.Optional(
			Type.Number({ description: "Row height in points", exclusiveMinimum: 0, maximum: 409 }),
		),
	},
	{
		additionalProperties: false,
		description: "XLSX formatting and layout changes for action=patch",
		minProperties: 1,
	},
);

const xlsxFormulaSchema = Type.Object(
	{
		cell: Type.String({ description: "Single unmerged A1 cell (case-insensitive)", minLength: 2 }),
		formula: Type.String({
			description:
				"Formula starting with = and a nonblank XML-safe body, no CR; at most 8192 UTF-16 code units; stored, never evaluated",
			minLength: 2,
			maxLength: 8192,
		}),
	},
	{ additionalProperties: false },
);

const pdfCommentSchema = Type.Object(
	{
		page: Type.Integer({ description: "1-based page containing the text", minimum: 1 }),
		text: Type.String({
			description:
				"Exact case-sensitive native-text phrase, matching once in LiteParse extraction order on the page; whitespace can cross lines. Highlight placement is approximate, not guaranteed",
			minLength: 1,
		}),
		comment: Type.String({ description: "Comment text stored in the annotation", minLength: 1 }),
		author: Type.String({ description: "Comment author name", minLength: 1 }),
	},
	{ additionalProperties: false },
);

export const fillerSchema = Type.Object(
	{
		format: Type.Optional(
			Type.Enum(["docx", "pdf", "pptx", "xlsx"], {
				type: "string",
				description:
					"Document or target format; for PDF read/search inferred from a .pdf path (case-insensitive)",
			}),
		),
		action: Type.Optional(
			Type.Enum(["read", "search", "write", "patch", "compose", "export"], {
				type: "string",
				description:
					"Operation; for a .pdf path defaults to search if query is present, otherwise read. Compose is DOCX shell/body insertion; export is Office-to-PDF with format=pdf",
			}),
		),
		view: Type.Optional(
			Type.Enum(["text", "formatting", "image", "structure", "review", "comments"], {
				type: "string",
				description:
					"image: LiteParse PNG screenshots at 96 DPI, using the PDF CropBox; AcroForm appearances may be missing, and PDF actions are not run. PDF comments: full unpaginated list including sensitive authors, text, and reply links",
			}),
		),
		path: Type.String({
			description:
				"Input path: document for read/search/patch/compose; PDF text/image read, search, and new PDF highlights require a regular PDF at most 32 MiB (also applies to the temporary PDF for Office images); Markdown source for DOCX/PPTX write; template for XLSX write; DOCX/PPTX/XLSX source for PDF export",
			minLength: 1,
		}),
		output: Type.Optional(
			Type.String({
				description:
					"Document path, distinct from every input except the primary input when overwrite_original is allowed and true. Required for view=image: output directory (existing or ending in /) or PNG prefix; writes prefix-N.png (physical page N), not inline images. Successful reads replace all matching prefix images, even outside the selected page range; use a fresh prefix",
				minLength: 1,
			}),
		),
		export_backend: Type.Optional(
			Type.Enum(["libreoffice", "wordcraft", "gridcraft"], {
				type: "string",
				description:
					"PDF export only. DOCX prefers wordcraft (requires wordcraft_review); XLSX prefers gridcraft (rejects disjoint print areas); PPTX uses libreoffice. Explicit choices never fall back. Automatic LibreOffice fallback is only for a missing CLI on POSIX, not a conversion failure or a DOCX review request.",
			}),
		),
		wordcraft_review: Type.Optional(
			Type.Enum(["clean", "markup"], {
				type: "string",
				description:
					"Required only when DOCX PDF export uses WordCraft (default if available or explicit). If needed, ask if unclear: clean omits printed review markup; markup requests printed comments and revisions. An explicit review request prevents LibreOffice fallback.",
			}),
		),
		query: Type.Optional(
			Type.String({
				description:
					"DOCX, PDF, or PPTX search query. PDF: JavaScript regex per extracted line unless literal=true; at most 8192 UTF-16 code units",
				minLength: 1,
			}),
		),
		review_offset: Type.Optional(
			Type.Integer({
				minimum: 0,
				default: 0,
				description: "DOCX review read: zero-based comment offset",
			}),
		),
		review_limit: Type.Optional(
			Type.Integer({
				minimum: 1,
				maximum: 50,
				default: 20,
				description: "DOCX review read: maximum comments; byte budget may return fewer",
			}),
		),
		track_changes: Type.Optional(
			Type.Enum(["accept", "reject", "all"], {
				type: "string",
				default: "accept",
				description: "DOCX text read/search revision view; all includes review spans and comments",
			}),
		),
		reference_docx: Type.Optional(
			Type.String({ description: "Reference DOCX for writes", minLength: 1 }),
		),
		patches: Type.Optional(docxPatchesSchema),
		docx_compose: Type.Optional(docxComposeSchema),
		docx_layout: Type.Optional(docxLayoutSchema),
		structure_part: Type.Optional(
			Type.String({
				pattern: "^word/(document|header[0-9]+|footer[0-9]+)\\.xml$",
				description:
					"DOCX structure read: story part; default word/document.xml; other story names returned in stories",
			}),
		),
		structure_offset: Type.Optional(
			Type.Integer({
				minimum: 0,
				default: 0,
				description: "DOCX structure read: zero-based paragraph offset per story",
			}),
		),
		structure_limit: Type.Optional(
			Type.Integer({
				minimum: 1,
				maximum: 100,
				default: 50,
				description: "DOCX structure read: maximum paragraphs per story; output byte-bounded",
			}),
		),
		tracked_replace: Type.Optional(
			Type.Object(
				{
					old: Type.String({
						minLength: 1,
						description: "Unique single-run main-story text to replace",
					}),
					new: Type.String({ description: "Replacement text; empty deletes" }),
					author: Type.String({ minLength: 1, description: "Tracked revision author" }),
					expected_sha256: Type.Optional(Type.String({ pattern: "^[0-9a-f]{64}$" })),
				},
				{
					additionalProperties: false,
					description:
						"DOCX patch alternative to patches; requires optional docxquisite on PATH and a distinct output (an existing output is replaced on success; overwrite_original replaces the source). No dry_run; restricted documents only, not general Word editing",
				},
			),
		),
		pptx_patches: Type.Optional(pptxPatchesSchema),
		reference_pptx: Type.Optional(
			Type.String({ description: "Reference PPTX for writes", minLength: 1 }),
		),
		source_csv: Type.Optional(
			Type.String({ description: "CSV source path for XLSX write", minLength: 1 }),
		),
		sheet: Type.Optional(
			Type.String({
				description:
					"XLSX worksheet name: case-sensitive for write/format patch, case-insensitive for formula patch",
				minLength: 1,
			}),
		),
		start_cell: Type.Optional(
			Type.String({
				description:
					"XLSX start row and default upper-left destination cell in A1 notation, such as A2; column_map destinations are absolute",
				minLength: 1,
			}),
		),
		range: Type.Optional(
			Type.String({
				description: "XLSX target cell or range in A1 notation, such as A2:D10",
				minLength: 1,
			}),
		),
		has_header: Type.Optional(
			Type.Boolean({ default: true, description: "Skip the first CSV record as a header" }),
		),
		value_mode: Type.Optional(
			Type.Enum(["text", "auto"], {
				type: "string",
				default: "text",
				description: "Write CSV fields as text, or infer only empty, number, and boolean values",
			}),
		),
		column_map: Type.Optional(
			Type.Record(Type.String({ minLength: 1 }), Type.String({ minLength: 1 }), {
				description:
					"Selected CSV source columns to unique absolute XLSX column letters: keys are all 1-based ordinals or all exact headers. Positive decimal keys without leading zeros are ordinals, not headers; header mapping requires has_header=true and unique CSV headers",
				minProperties: 1,
			}),
		),
		pdf_comments: Type.Optional(
			Type.Array(pdfCommentSchema, {
				minItems: 1,
				maxItems: 100,
				description:
					"PDF patch: 1–100 approximate highlights of native text using LiteParse word boxes (no OCR), validated before one atomic output. Unusable geometry, rotated pages, and signature fields are rejected. Results return new comment ids and counts, never comment or highlighted text",
			}),
		),
		pdf_comment_edits: Type.Optional(
			Type.Array(
				Type.Object(
					{
						id: Type.String({ description: "Comment id from a prior result", minLength: 1 }),
						comment: Type.String({ description: "Replacement comment text", minLength: 1 }),
					},
					{ additionalProperties: false },
				),
				{
					minItems: 1,
					maxItems: 100,
					description:
						"PDF patch: replace the text of 1–100 comments on supported annotations, including comments created by other PDF applications. Use ids from view=comments or prior patch results; stale or unknown ids fail the whole call. Can be combined with pdf_comments in one atomic output",
				},
			),
		),
		xlsx_patches: Type.Optional(xlsxPatchesSchema),
		xlsx_formula: Type.Optional({
			...xlsxFormulaSchema,
			description:
				"XLSX patch single formula; mutually exclusive with xlsx_formulas, xlsx_formula_sheets, range, and xlsx_patches. Requires sheet and output (distinct unless overwrite_original is true); other caches may be stale",
		}),
		xlsx_formulas: Type.Optional(
			Type.Array(xlsxFormulaSchema, {
				minItems: 1,
				maxItems: 1000,
				description:
					"Atomic XLSX formula batch on one sheet, 1–1000 explicit unique cells (case-insensitive). Mutually exclusive with xlsx_formula, xlsx_formula_sheets, range, and xlsx_patches. Requires sheet and output (distinct unless overwrite_original is true); dry_run validates all targets without writing. Returns cells/count, never formulas or values; other caches may be stale",
			}),
		),
		xlsx_formula_sheets: Type.Optional(
			Type.Array(
				Type.Object(
					{
						sheet: Type.String({ minLength: 1 }),
						formulas: Type.Array(xlsxFormulaSchema, { minItems: 1, maxItems: 1000 }),
					},
					{ additionalProperties: false },
				),
				{
					minItems: 1,
					maxItems: 1000,
					description:
						"Atomic multi-worksheet formula batch: 1–1000 total explicit cells; unique normalized cells per sheet and unique resolved worksheets (names case-insensitive). Mutually exclusive with sheet, xlsx_formula, xlsx_formulas, range, xlsx_patches. Requires output (distinct unless overwrite_original is true); dry_run validates without writing. Returns sheets with normalized cells/count and total formulaCount, never formulas or values",
				},
			),
		),
		xlsx_recalculate: Type.Optional(
			Type.Boolean({
				description:
					"XLSX recalculation request; must be true. Mutually exclusive with sheet, range, xlsx_patches, xlsx_formula, xlsx_formulas, and xlsx_formula_sheets. Requires distinct output unless overwrite_original is true; dry_run preserves output. Recomputes every formula cell's cached value with headless LibreOffice and writes only those cached values, leaving formulas and non-formula cells unchanged. Returns counts, written and warnings, never formula text or values. With zero formulas written is false and output is untouched. Requires libreoffice on PATH.",
			}),
		),
		dry_run: Type.Optional(
			Type.Boolean({
				default: false,
				description:
					"Validate and report without creating or replacing output; output remains required for DOCX compose, DOCX/PPTX patch or XLSX write/patch. Not supported with tracked_replace or PDF export",
			}),
		),
		overwrite_original: Type.Optional(
			Type.Boolean({
				default: false,
				description:
					"Allow the output to be the input path, replacing the source file on successful publication (DOCX patch, PPTX patch, XLSX patch, XLSX write, XLSX recalculation). Without it the output must differ from the input. An existing distinct output is always replaced on success; a dry run never writes. Not accepted for DOCX/PPTX Markdown writes.",
			}),
		),
		literal: Type.Optional(
			Type.Boolean({
				default: false,
				description: "Treat a PDF search query as literal text instead of a regular expression",
			}),
		),
		ignore_case: Type.Optional(
			Type.Boolean({ default: false, description: "Ignore case for DOCX or PDF search" }),
		),
		ocr: Type.Optional(
			Type.Boolean({
				default: false,
				description:
					"PDF text read/search only: enable approximate English OCR with existing local Tesseract eng.traineddata",
			}),
		),
		first_page: Type.Optional(
			Type.Integer({
				description:
					"First 1-based inclusive page for PDF read/search or DOCX/PPTX/XLSX image read; must not exceed last_page. Defaults to 1; maximum 100000",
				minimum: 1,
			}),
		),
		last_page: Type.Optional(
			Type.Integer({
				description:
					"Last 1-based inclusive page for PDF read/search or DOCX/PPTX/XLSX image read; must not precede first_page. Defaults to all remaining pages; maximum 100000. Image reads fail above 20 selected pages or 64 MiB total PNG output",
				minimum: 1,
			}),
		),
	},
	{ additionalProperties: false },
);

export type FillerInput = Static<typeof fillerSchema>;
type NormalizedInput = FillerInput & {
	format: NonNullable<FillerInput["format"]>;
	action: NonNullable<FillerInput["action"]>;
};

type ControlField = Exclude<keyof FillerInput, "format" | "action" | "view" | "path">;

// Keep first-error precedence independent of schema and request property order.
const controlFields: ControlField[] = [
	"output",
	"export_backend",
	"wordcraft_review",
	"query",
	"track_changes",
	"review_offset",
	"review_limit",
	"reference_docx",
	"pptx_patches",
	"reference_pptx",
	"patches",
	"docx_compose",
	"docx_layout",
	"structure_part",
	"structure_offset",
	"structure_limit",
	"tracked_replace",
	"source_csv",
	"sheet",
	"start_cell",
	"range",
	"has_header",
	"value_mode",
	"column_map",
	"pdf_comments",
	"pdf_comment_edits",
	"xlsx_patches",
	"xlsx_formula",
	"xlsx_formulas",
	"xlsx_formula_sheets",
	"xlsx_recalculate",
	"dry_run",
	"overwrite_original",
	"literal",
	"ignore_case",
	"ocr",
	"first_page",
	"last_page",
];

export function normalizePath(path: string, cwd: string): string {
	const withoutAt = path.startsWith("@") ? path.slice(1) : path;
	if (!withoutAt) throw new Error("Path must not be empty");
	return resolve(cwd, withoutAt);
}

function validatePageRange(input: NormalizedInput): void {
	if (input.first_page !== undefined && input.first_page < 1) {
		throw new Error("first_page must be at least 1");
	}
	if (input.last_page !== undefined && input.last_page < 1) {
		throw new Error("last_page must be at least 1");
	}
	if (
		input.first_page !== undefined &&
		input.last_page !== undefined &&
		input.first_page > input.last_page
	) {
		throw new Error("first_page cannot be greater than last_page");
	}
}

function assertParameters(input: NormalizedInput, allowed: readonly ControlField[]): void {
	for (const field of controlFields) {
		if (input[field] !== undefined && !allowed.includes(field)) {
			throw new Error(`${input.format.toUpperCase()} ${input.action} does not accept ${field}`);
		}
	}
}

function isOfficeImageRead({ action, view, format }: NormalizedInput): boolean {
	return (
		action === "read" &&
		view === "image" &&
		(format === "docx" || format === "pptx" || format === "xlsx")
	);
}

function assertSupported(input: NormalizedInput): void {
	if (!input.path) throw new Error("path must not be empty");
	if (input.action === "export") {
		if (input.format !== "pdf" || input.view !== undefined || !input.output)
			throw new Error("Export requires format=pdf, output, and no view");
		assertParameters(input, ["output", "export_backend", "wordcraft_review"]);
		return;
	}
	if (input.action === "compose") {
		if (
			input.format !== "docx" ||
			input.view !== undefined ||
			!input.output ||
			input.docx_compose === undefined
		)
			throw new Error("Compose requires format=docx, output, docx_compose, and no view");
		assertParameters(input, ["output", "docx_compose", "dry_run"]);
		return;
	}
	if (isOfficeImageRead(input)) {
		if (!input.output) throw new Error(`${input.format.toUpperCase()} image reads require output`);
		assertParameters(input, ["output", "first_page", "last_page"]);
		return;
	}
	if (input.format === "docx" || input.format === "pptx") {
		const docx = input.format === "docx";
		const format = docx ? "DOCX" : "PPTX";
		if (input.action === "read") {
			if (docx && input.view === "structure") {
				assertParameters(input, ["structure_part", "structure_offset", "structure_limit"]);
				return;
			}
			if (docx && input.view === "review") {
				assertParameters(input, ["review_offset", "review_limit"]);
				return;
			}
			if (input.view !== "text" && input.view !== "formatting") {
				const views = docx ? ", view=structure, view=review" : "";
				throw new Error(
					`${format} read requires view=text, view=formatting${views}, or view=image`,
				);
			}
			assertParameters(input, docx && input.view === "text" ? ["track_changes"] : []);
			return;
		}
		if (input.action === "search") {
			if (input.view !== undefined && input.view !== "text") {
				throw new Error(`${format} search requires view=text or no view`);
			}
			if (!input.query) throw new Error(`${format} search requires query`);
			assertParameters(
				input,
				docx ? ["query", "ignore_case", "track_changes"] : ["query", "ignore_case"],
			);
			return;
		}
		const writing = input.action === "write";
		if (input.view !== undefined || !input.output) {
			throw new Error(
				`${format} ${writing ? "write" : "patch"} requires output and does not accept view`,
			);
		}
		if (writing) {
			assertParameters(input, ["output", docx ? "reference_docx" : "reference_pptx"]);
			return;
		}
		if (!docx) {
			if (input.pptx_patches === undefined) throw new Error("PPTX patch requires pptx_patches");
			assertParameters(input, ["output", "pptx_patches", "dry_run", "overwrite_original"]);
			return;
		}
		if (
			[input.patches, input.tracked_replace, input.docx_layout].filter(
				(value) => value !== undefined,
			).length !== 1
		) {
			throw new Error(
				"DOCX patch requires exactly one of patches or tracked_replace or docx_layout",
			);
		}
		if (input.docx_layout !== undefined) {
			assertParameters(input, ["output", "docx_layout", "dry_run", "overwrite_original"]);
		} else if (input.tracked_replace !== undefined) {
			assertParameters(input, ["output", "tracked_replace", "overwrite_original"]);
			validateTrackedReplacement(input.tracked_replace);
		} else {
			assertParameters(input, ["output", "patches", "dry_run", "overwrite_original"]);
		}
		return;
	}

	if (input.format === "xlsx") {
		if (input.action === "read") {
			if (input.view !== "structure")
				throw new Error("XLSX read requires view=structure or view=image");
			assertParameters(input, []);
			return;
		}
		if (input.action === "search") throw new Error("XLSX search is not supported");
		if (input.action === "write") {
			if (input.view !== undefined) throw new Error("XLSX write does not accept view");
			if (!input.output || !input.source_csv || !input.sheet || !input.start_cell) {
				throw new Error("XLSX write requires output, source_csv, sheet, and start_cell");
			}
			assertParameters(input, [
				"output",
				"source_csv",
				"sheet",
				"start_cell",
				"has_header",
				"value_mode",
				"column_map",
				"dry_run",
				"overwrite_original",
			]);
			return;
		}
		if (input.view !== undefined) throw new Error("XLSX patch does not accept view");
		if (input.xlsx_recalculate !== undefined) {
			if (!input.output) throw new Error("XLSX recalculation requires output");
			if (input.xlsx_recalculate !== true) throw new Error("xlsx_recalculate must be true");
			assertParameters(input, ["output", "xlsx_recalculate", "dry_run", "overwrite_original"]);
			return;
		}
		if (input.xlsx_formula_sheets !== undefined) {
			if (!input.output) throw new Error("XLSX formula patch requires output");
			assertParameters(input, ["output", "xlsx_formula_sheets", "dry_run", "overwrite_original"]);
			validateXlsxFormulaSheets(input.xlsx_formula_sheets);
			return;
		}
		if (input.xlsx_formula !== undefined || input.xlsx_formulas !== undefined) {
			if (!input.output || !input.sheet)
				throw new Error("XLSX formula patch requires output and sheet");
			if (input.xlsx_formula !== undefined && input.xlsx_formulas !== undefined)
				throw new Error("Use exactly one of xlsx_formula and xlsx_formulas");
			assertParameters(input, [
				"output",
				"sheet",
				"xlsx_formula",
				"xlsx_formulas",
				"dry_run",
				"overwrite_original",
			]);
			if (input.xlsx_formulas !== undefined) validateXlsxFormulas(input.xlsx_formulas);
			else validateXlsxFormula(input.xlsx_formula);
			return;
		}
		if (!input.output || !input.sheet || !input.range || !input.xlsx_patches) {
			throw new Error("XLSX patch requires output, sheet, range, and xlsx_patches");
		}
		assertParameters(input, [
			"output",
			"sheet",
			"range",
			"xlsx_patches",
			"dry_run",
			"overwrite_original",
		]);
		return;
	}

	if (input.action === "write") throw new Error("PDF write operations are not supported");
	if (input.action === "patch") {
		if (input.view !== undefined || !input.output) {
			throw new Error("PDF patch requires output and does not accept view");
		}
		if (input.pdf_comments === undefined && input.pdf_comment_edits === undefined) {
			throw new Error("PDF patch requires pdf_comments or pdf_comment_edits");
		}
		assertParameters(input, ["output", "pdf_comments", "pdf_comment_edits", "dry_run"]);
		return;
	}
	if (input.action === "search") {
		if (input.view !== undefined && input.view !== "text") {
			throw new Error("PDF search requires view=text or no view");
		}
		if (!input.query) throw new Error("PDF search requires query");
		assertParameters(input, ["query", "literal", "ignore_case", "ocr", "first_page", "last_page"]);
		return;
	}
	if (input.view === "comments") {
		assertParameters(input, []);
		return;
	}
	if (input.view !== "text" && input.view !== "image") {
		throw new Error("PDF read requires view=text, view=image, or view=comments");
	}
	if (input.view === "image") {
		if (!input.output) throw new Error("PDF image reads require output");
		assertParameters(input, ["output", "first_page", "last_page"]);
		return;
	}
	assertParameters(input, ["ocr", "first_page", "last_page"]);
}

export interface FillerResult {
	text: string;
	details: Record<string, unknown>;
}

function jsonResult(result: object): FillerResult {
	return { text: JSON.stringify(result, null, 2), details: result as Record<string, unknown> };
}

async function withFileMutationQueue<T>(output: string, mutate: () => Promise<T>): Promise<T> {
	let started = false;
	try {
		return await queueFileMutation(output, () => {
			started = true;
			return mutate();
		});
	} catch (error) {
		// Pi's queue can fail resolving the key before it calls the operation.
		if (!started) throw new Error("Could not resolve output path for file mutation");
		throw error;
	}
}

export async function executeFiller(
	request: FillerInput,
	cwd: string,
	signal?: AbortSignal,
): Promise<FillerResult> {
	const pdfPath =
		typeof request.path === "string" && extname(request.path).toLowerCase() === ".pdf";
	const action =
		request.action ??
		(pdfPath && (request.format === undefined || request.format === "pdf")
			? request.query !== undefined
				? "search"
				: "read"
			: undefined);
	const format =
		request.format ?? (pdfPath && (action === "read" || action === "search") ? "pdf" : undefined);
	if (!format || !action)
		throw new Error(
			"format and action are required except for PDF reads and searches on .pdf paths",
		);
	const input: NormalizedInput = {
		...request,
		format,
		action,
		view: request.view ?? (format === "pdf" && action === "read" ? "text" : undefined),
	};
	assertSupported(input);
	validatePageRange(input);
	const path = normalizePath(input.path, cwd);
	const range = { firstPage: input.first_page, lastPage: input.last_page };
	if (input.action === "export") {
		const output = normalizePath(input.output ?? "", cwd);
		const result = await withFileMutationQueue(output, () =>
			exportOfficePdf(path, output, {
				signal,
				backend: input.export_backend,
				wordcraftReview: input.wordcraft_review,
			}),
		);
		return { text: JSON.stringify(result, null, 2), details: { ...result } };
	}
	if (input.action === "compose") {
		const output = normalizePath(input.output ?? "", cwd);
		const spec = input.docx_compose;
		if (!spec) throw new Error("Missing docx_compose");
		const result = await withFileMutationQueue(output, () =>
			composeDocx(
				path,
				output,
				{ ...spec, body_path: normalizePath(spec.body_path, cwd) },
				input.dry_run,
			),
		);
		return { text: JSON.stringify(result, null, 2), details: { ...result } };
	}

	if (input.view === "image") {
		const output = normalizePath(input.output ?? "", cwd);
		const destination =
			input.output?.endsWith("/") || input.output?.endsWith(sep) ? `${output}/` : output;
		if (signal?.aborted) throw new Error("Operation aborted");
		const temporary = isOfficeImageRead(input)
			? await mkdtemp(join(tmpdir(), `pi-filler-${input.format}-`))
			: undefined;
		let pdf = path;
		try {
			if (temporary) {
				const converted = await runCommand(
					"libreoffice",
					[
						`-env:UserInstallation=${pathToFileURL(join(temporary, "profile")).href}`,
						"--headless",
						"--convert-to",
						"pdf",
						"--outdir",
						temporary,
						path,
					],
					{ signal, hideErrorDiagnostics: input.format === "xlsx", cwd: temporary },
				);
				if (converted.code !== 0) throw commandError(converted, "libreoffice");
				pdf = join(temporary, `${basename(path, extname(path))}.pdf`);
			}
			const files = await withFileMutationQueue(output, () =>
				renderPdfPages(pdf, destination, range, { signal }),
			);
			const unit = input.format === "pptx" ? "slide" : "page";
			return {
				text: `Rendered ${files.length} ${unit} image${files.length === 1 ? "" : "s"}:\n${files.join("\n")}`,
				details: { files },
			};
		} finally {
			if (temporary) await rm(temporary, { recursive: true, force: true });
		}
	}

	if (input.format === "docx" || input.format === "pptx") {
		const docx = input.format === "docx";
		if (docx && input.action === "read" && input.view === "structure") {
			const result = await inspectDocxLayout(
				path,
				input.structure_offset,
				input.structure_limit,
				input.structure_part,
			);
			return { text: JSON.stringify(result, null, 2), details: { sha256: result.sha256 } };
		}
		if (docx && input.action === "read" && input.view === "review") {
			const review = await inspectDocxReview(path, input.review_offset, input.review_limit);
			return {
				text: JSON.stringify(review, null, 2),
				details: {
					totalComments: review.totalComments,
					returned: review.returned,
					nextOffset: review.nextOffset,
				},
			};
		}
		if (input.action === "read" && input.view === "formatting") {
			const formatting = await (docx ? inspectDocx : inspectPptx)(path);
			return { text: JSON.stringify(formatting, null, 2), details: { formatting } };
		}
		if (input.action === "read") {
			const result = docx
				? await readDocxText(path, { signal, trackChanges: input.track_changes })
				: await readPptxText(path, { signal });
			return { text: result.text, details: { truncation: result.truncation } };
		}
		if (input.action === "search") {
			const search = docx ? searchDocx : searchPptx;
			const result = await search(path, input.query ?? "", {
				ignoreCase: input.ignore_case,
				signal,
				...(docx ? { trackChanges: input.track_changes } : {}),
			});
			return {
				text:
					result.matchCount === 0
						? "No matches found"
						: result.truncation.truncated
							? `${result.text}${result.text ? "\n\n" : ""}[Search output truncated; ${result.matchCount} matching line(s)]`
							: result.text,
				details: { matchCount: result.matchCount, truncation: result.truncation },
			};
		}
		const output = normalizePath(input.output ?? "", cwd);
		if (input.action === "patch") {
			if (docx && input.docx_layout !== undefined) {
				const spec = input.docx_layout;
				const result = await withFileMutationQueue(output, () =>
					patchDocxLayout(path, output, spec, input.dry_run, input.overwrite_original),
				);
				return { text: JSON.stringify(result, null, 2), details: { ...result } };
			}
			if (docx) {
				const result = await withFileMutationQueue(output, async () =>
					input.tracked_replace !== undefined
						? replaceTracked(
								path,
								output,
								input.tracked_replace,
								cwd,
								signal,
								input.overwrite_original === true,
							)
						: patchDocx(
								path,
								output,
								input.patches as DocxPatchSet,
								input.dry_run,
								input.overwrite_original === true,
							),
				);
				return jsonResult(result);
			}
			const result = await withFileMutationQueue(output, () =>
				patchPptx(
					path,
					output,
					input.pptx_patches as PptxPatchSet,
					input.dry_run,
					input.overwrite_original === true,
				),
			);
			return jsonResult(result);
		}

		const reference = docx ? input.reference_docx : input.reference_pptx;
		const referencePath = reference ? normalizePath(reference, cwd) : undefined;
		await withFileMutationQueue(output, () => {
			const options = { signal, cwd: dirname(path) };
			return docx
				? writeDocx(path, output, { ...options, referenceDocx: referencePath })
				: writePptx(path, output, { ...options, referencePptx: referencePath });
		});
		return { text: `Wrote ${output}`, details: { output } };
	}

	if (input.format === "xlsx") {
		if (input.action === "read") {
			return jsonResult(await inspectXlsxStructure(path));
		}
		const output = normalizePath(input.output ?? "", cwd);
		if (input.action === "write") {
			const sourceCsv = normalizePath(input.source_csv ?? "", cwd);
			const result = await withFileMutationQueue(output, () =>
				fillXlsxFromCsv(path, sourceCsv, output, {
					sheet: input.sheet ?? "",
					startCell: input.start_cell ?? "",
					hasHeader: input.has_header,
					valueMode: input.value_mode,
					columnMap: input.column_map,
					dryRun: input.dry_run,
					signal,
					overwriteOriginal: input.overwrite_original === true,
				}),
			);
			return jsonResult(result);
		}
		if (input.xlsx_recalculate !== undefined) {
			const result = await withFileMutationQueue(output, () =>
				recalculateXlsx(path, output, input.dry_run, signal, input.overwrite_original === true),
			);
			return { text: JSON.stringify(result, null, 2), details: { ...result } };
		}
		if (input.xlsx_formula_sheets !== undefined) {
			const result = await withFileMutationQueue(output, () =>
				patchXlsxFormulaSheets(
					path,
					output,
					input.xlsx_formula_sheets ?? [],
					input.dry_run,
					signal,
					input.overwrite_original === true,
				),
			);
			return { text: JSON.stringify(result, null, 2), details: { ...result } };
		}
		const formula = input.xlsx_formulas ?? input.xlsx_formula;
		if (formula !== undefined) {
			const result = await withFileMutationQueue(output, () =>
				patchXlsxFormula(
					path,
					output,
					input.sheet ?? "",
					formula,
					input.dry_run,
					signal,
					input.overwrite_original === true,
				),
			);
			return { text: JSON.stringify(result, null, 2), details: { ...result } };
		}
		const result = await withFileMutationQueue(output, () =>
			patchXlsx(
				path,
				output,
				{
					sheet: input.sheet ?? "",
					range: input.range ?? "",
					patches: input.xlsx_patches as XlsxPatchSet,
				},
				input.dry_run,
				signal,
				input.overwrite_original === true,
			),
		);
		return jsonResult(result);
	}

	if (input.action === "patch") {
		const output = normalizePath(input.output ?? "", cwd);
		if (output === path) throw new Error("PDF patch output must differ from input");
		const result = await withFileMutationQueue(output, () =>
			annotatePdf(
				path,
				output,
				{
					comments: input.pdf_comments as PdfComment[] | undefined,
					edits: input.pdf_comment_edits,
				},
				input.dry_run === true,
				{ signal },
			),
		);
		return jsonResult(result);
	}
	if (input.action === "search") {
		const result = await searchPdf(path, input.query ?? "", {
			...range,
			ignoreCase: input.ignore_case,
			literal: input.literal,
			ocr: input.ocr,
			signal,
		});
		return {
			text: result.truncation.truncated
				? `${result.text}${result.text ? "\n\n" : ""}[PDF search output truncated; ${result.matchCount} matching line(s) total. Narrow the page range or query.]`
				: result.text || "No matches found",
			details: { matchCount: result.matchCount, truncation: result.truncation },
		};
	}
	if (input.view === "comments") {
		const comments = await listPdfComments(path);
		return {
			text: JSON.stringify(comments, null, 2),
			details: { commentCount: comments.length },
		};
	}
	const result = await readPdfText(path, range, { signal, ocr: input.ocr });
	const notice =
		result.lastPage === null
			? `[No pages returned; requested first page ${result.firstPage} exceeds total pages ${result.totalPages}.]`
			: result.truncation.truncated
				? `[PDF text truncated; selected pages ${result.firstPage}–${result.lastPage} are not fully shown. Reread from page ${result.continuationPage} with a smaller range; if one page still truncates, inspect its image.]`
				: "";
	return {
		text: notice ? `${notice}${result.text ? `\n\n${result.text}` : ""}` : result.text,
		details: {
			truncation: result.truncation,
			pagination: result.pagination,
			totalPages: result.totalPages,
			firstPage: result.firstPage,
			lastPage: result.lastPage,
			continuationPage: result.continuationPage,
		},
	};
}

export default function extension(pi: ExtensionAPI): void {
	pi.registerTool({
		name: "filler",
		label: "Filler",
		description:
			"Work directly with local DOCX, PDF, PPTX, and XLSX files. Read, search, or render; write DOCX/PPTX from Markdown; compose a DOCX cover/body, audit or patch indexed story layout, clone safe table rows and bound images; export Office files to PDF with backend evidence; annotate PDF comments; or inspect/fill/format XLSX, set formulas without evaluation, and recalculate cached values with LibreOffice (xlsx_recalculate).",
		promptSnippet:
			"Work directly with local DOCX, PDF, PPTX, and XLSX files using supported format/action/view combinations.",
		promptGuidelines: [
			"For an ordinary PDF text read use path ending in .pdf; add query for search. The extension is case-insensitive. Explicit PDF read defaults to text; other formats and mutations require explicit format and action. PDF text uses LiteParse with OCR off by default, defaults to all pages, and marks physical pages with original pagination; first_page/last_page are inclusive (maximum 100000). Extraction is lossy; use images to inspect uncertain content.",
			"Use filler when a supported deterministic local DOCX, PDF, PPTX, or XLSX operation satisfies the task; choose a supported format/action/view combination and provide only that operation's fields.",
			"For filler reads, use DOCX structure (indexed explicit story layout), text, formatting, review, or image; PPTX text, formatting, or image; PDF text, comments, or image; or XLSX structure or image. DOCX review returns bounded comment text, authors, main-document anchor excerpts, and supported legacy reply/resolution metadata; review_offset defaults to 0 and review_limit to 20 (max 50). Follow nextOffset; text/excerpts may be truncated and modern thread metadata may be unsupported.",
			"For filler searches, use DOCX, PPTX, or PDF text (or omit view); XLSX search is unsupported. PDF search matches LiteParse text lines, case-sensitive by default (ignore_case: true to fold case). It returns physical page excerpts and a total matching-line count for the inclusive range even when excerpts are truncated. PDF text read/search input is limited to 32 MiB; a search has a 30-second whole-search timeout with no partial result. On timeout narrow the page range or simplify the query; a smaller range cannot bypass the input size limit.",
			"Use ocr: true only for PDF text read/search when requested for scans. English OCR is approximate and needs existing local eng.traineddata (the operator can set TESSDATA_PREFIX). Prefer a narrow page range; inspect page images when results are uncertain. OCR does not create a text layer or enable highlights on scans.",
			"For DOCX structure reads, structure_offset defaults to 0 and structure_limit to 50 (max 100); structure_part selects a story (default word/document.xml), with available names in stories; follow nextOffset. Large explicit records may omit runs/properties. Indexes are 1-based within each story part; excerpts and output are bounded. Only explicit properties and docDefaults are audited, not effective inherited appearance. For DOCX patch use docx_layout instead of patches/tracked_replace: optional part (word/document.xml by default, or word/headerN.xml/word/footerN.xml), paragraphs [{from,to?,font?,size?,clearStyle?,clearRunStyle?,clearPageBreaks?,alignment?,line?,before?,after?,left?,hanging?,underline?,keepNext?,keepLines?,pageBreakBefore?}], cloneRows [{table,row,count,content: keep|clear_text,labels?}], imageBounds {width,height}. Font size is points; spacing/indents are twips except line, in 240ths of a line (360=1.5). Rules run before clones; keepNext false ends a grouped block. clearStyle removes the paragraph style and clearRunStyle removes ordinary character styles, not inherited defaults. clearPageBreaks removes explicit page breaks, not line/column breaks. sectionReferences maps section/header/footer types to editable story parts. Row clones preserve gridSpan/widths/borders, reject vertical/legacy merges and reference-bearing rows; labels replace first-cell text. Image bounds are cm, preserve ratio and never upscale; math/text boxes and VML images are not reformatted/resized. Render to check pagination.",
			"DOCX compose uses path (shell DOCX), output (distinct from both inputs), and docx_compose {body_path,replace_from,body_from?,expected_sha256?}; anchors are unique exact direct-body paragraph text. The shell anchor and all later body elements are replaced, keeping the cover prefix and final section/header/footer package. Donor body_from is included, or all donor body elements are used. Images, external http(s)/mailto hyperlinks, styles and ordinary numbering are remapped. Unsupported dependencies (including differing themes, fields, notes, revisions, donor VML or internal hyperlinks) fail before writing. Returns input hashes and dependency counts; dry_run validates without publication. Old ancillary template parts may remain: not a confidentiality sanitizer. Inspect/render before distribution.",
			"For filler PDF comments, use format pdf, action patch, path (input), output (distinct file; an existing output is replaced on success), and pdf_comments [{page, text, comment, author}, ...] (1–100 items, 1-based page). Use exact case-sensitive native text that occurs once in LiteParse's extraction order; whitespace can span lines. New highlights require a regular PDF up to 32 MiB and usable word boxes (no OCR). Placement is approximate, not guaranteed; inspect the output visually if placement matters. Comment and author are stored in the highlight annotation. Results return new comment ids. To edit existing comments, including comments from other PDF applications, use pdf_comment_edits [{id, comment}, ...] with ids from a prior result or format pdf, action read, view comments. Editing preserves author and annotation geometry; rich-text formatting is removed so the replacement is consistent in viewers. FreeText edits remove the cached appearance to avoid stale text; viewers may regenerate it. Comments may be replies; view comments returns subtype and inReplyTo when available, but does not create replies. Listing excludes popup and widget annotations and includes annotations with /Contents or /RC. Existing unique pi-filler IDs are preserved; other comments use content-bound locators that an edit persists. Stale or unknown ids fail the whole call. Listing returns the full unpaginated list, including sensitive authors, comment text, and anchors when available. Highlight creation rejects rotated pages; patching PDFs with signature fields or PDFs that cannot be loaded without a password is unsupported. Comments are not deletable. Patch results return counts, pages, and new ids, never comment or highlighted text. dry_run validates without writing. PDF write is unsupported.",
			"For final PDF export use format pdf, action export, path (DOCX/PPTX/XLSX), distinct output (.pdf), and no view. DOCX prefers WordCraft in strict mode: when WordCraft is used, ask if the required wordcraft_review choice is unclear, clean (no printed review markup) or markup (requests printed comments and revisions). XLSX prefers GridCraft, which rejects disjoint print areas; PPTX uses LibreOffice. Select export_backend explicitly only when intended: wordcraft for DOCX, gridcraft for XLSX, libreoffice for all (no wordcraft_review). LibreOffice fallback is only for a missing CLI on POSIX with no explicit backend or review request. Do not silently retry failed exports with another renderer.",
			"PDF export reports the actual backend/version, pageCount, output and warnings, not document contents or XLSX diagnostics. Page count does not guarantee content coverage or Microsoft Office fidelity. LibreOffice may print hidden content; XLSX renderers may recalculate formulas. Do not read private workbook or PDF contents into model context just to export. Review the PDF locally before sharing, including pagination, overflow and review visibility. Clean is not sanitization. Cleanup failure means private temporary files may remain.",
			"Existing distinct outputs are replaced on success. Set overwrite_original: true only when the operator or agent intends to replace the source file itself (DOCX patch, PPTX patch, XLSX patch, XLSX write, XLSX recalculation); a dry run never writes. Output must not alias any input, including references and CSV, except the primary input with overwrite_original: true. For in-place writes, use the primary input path.",
			"For image output (view=image), use a directory (existing or ending in /) or PNG prefix. Success replaces all matching prefix images, even outside the selected range; use a fresh prefix to retain earlier images. DOCX, PPTX, and XLSX convert through LibreOffice; XLSX images render workbook print pages and do not accept sheet. first_page and last_page are 1-based inclusive, default to the whole PDF, and may select at most 20 existing pages per call. The original or temporary PDF must fit 32 MiB; PNGs must fit 64 MiB total. LiteParse screenshots use the CropBox at 96 DPI; form appearances may be missing and PDF actions are not run. Use a separate viewer if you need the MediaBox, form fidelity, or higher resolution.",
			"For DOCX/PPTX writes, path is Markdown and output is the new document; reference_docx/reference_pptx is optional. Text conversion uses pandoc (or Weavon on PATH as pandoc): DOCX uses Pandoc Markdown (smart typography disabled), including native review spans; PPTX uses GFM Markdown. DOCX generation is not a lossless round trip of an existing Word layout. For XLSX writes, path is the template and source_csv, sheet, A1-style start_cell, and output are required; column_map optionally maps selected CSV ordinals or exact headers to unique absolute XLSX columns. Positive decimal keys without leading zeros are ordinals, not headers; header mapping requires has_header=true and unique CSV headers. Sheet names are case-sensitive for writes and formatting patches, case-insensitive for formula patches.",
			"When an XLSX write or patch can perform the requested deterministic transformation without inspecting CSV or cell contents, do not read those contents into model context merely to carry out the transformation. Processing stays local and results do not return cell or CSV contents.",
			"For filler patches, provide a new output path plus DOCX patches or docx_layout, PPTX pptx_patches, or XLSX sheet, A1-style range, and xlsx_patches. PPTX text replacements target slide text paragraphs and may name a 1-based slide. dry_run: true still requires output but does not create or replace it.",
			"Use filler XLSX patch with output and xlsx_recalculate: true alone to recompute all formula cached values with headless LibreOffice (requires libreoffice on PATH); it writes only cached values, never formulas or results, and refuses external links. Check written: zero formulas leave output untouched. Its results are LibreOffice results, not Excel results.",
			"Use filler XLSX patch with sheet and either xlsx_formula {cell, formula} or xlsx_formulas [{cell, formula}, ...], mutually exclusive with each other and range/xlsx_patches. Alternatively use xlsx_formula_sheets [{sheet, formulas:[{cell, formula}, ...]}, ...] without sheet/xlsx_formula/xlsx_formulas/range/xlsx_patches for one atomic multi-worksheet edit: 1–1000 total targets, unique case-insensitive resolved worksheets; returns sheets with normalized cells and per-sheet formulaCount plus total formulaCount. Batches contain 1–1000 explicit cells on one sheet, with no duplicate case-normalized addresses; every target is validated before atomic publication. Creates absent cells or replaces existing values/formulas, preserving styles. cell must be one explicit unmerged A1 address; formula must start with =, have a nonblank body, use valid XML characters without CR, and be at most 8192 UTF-16 code units. Batch results contain normalized cells and formulaCount, never values/formulas. Requires output (distinct unless overwrite_original is true); dry_run preserves output. Stores an ordinary formula without evaluating it, requests full automatic recalculation on open, and leaves other formula caches unchanged (possibly stale). Conventional xl/calcChain.xml calculation order caches are discarded with their relationship/content type (included in changedParts); nonstandard or ambiguous chains are rejected. This does not calculate dependent caches. Signed packages, shared/array/dataTable formulas, ambiguous rows/cells, and unsupported formula metadata are rejected. Formula and workbook values stay local and are not returned.",
			"For near-final DOCX files where fidelity and preserving unrelated package parts matter, prefer tracked_replace over conversion round-trips when a supported tracked text edit is suitable; it is not a renderer or general editor and does not support untracked edits or guarantee Word fidelity. DOCX patch alternatively accepts exactly one tracked_replace {old, new, author, expected_sha256?}, not patches. Requires independently installed docxquisite on PATH and a distinct output (an existing output is replaced on success), no view or dry_run (even false). old and author must be nonempty; empty new deletes. The optional source SHA-256 is lowercase 64 hex. Restricted to one unique single-run main-story match; existing revisions and complex documents may be rejected. Processing stays local; requested text/author and toolkit diagnostics are not returned. Structural checks do not prove Word rendering. Transport/protocol failure may leave an output: inspect it before retrying; no automatic cleanup or retry.",
			"For filler DOCX text reads/searches, track_changes defaults to accept; use reject for the pre-edit text or all for insertion/deletion spans and comments. This selects an extraction view, not native Word acceptance/rejection. PDF queries are Unicode JavaScript regular expressions by default; use literal: true for literal text. XLSX writes skip a header and preserve text by default.",
			"For filler results, DOCX/PPTX search may be truncated; narrow its query. PDF text may be truncated; follow the in-content notice and reread from its indicated page, or inspect an image if a single page truncates. PDF search may be truncated; narrow its page range or query.",
		],
		parameters: fillerSchema,
		async execute(_toolCallId, input, signal, _onUpdate, ctx: ExtensionContext) {
			const result = await executeFiller(input, ctx.cwd, signal);
			return { content: [{ type: "text", text: result.text }], details: result.details };
		},
	});
}
