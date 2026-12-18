import { dirname, extname, resolve } from "node:path";
import type { ExtensionAPI, ExtensionContext } from "@earendil-works/pi-coding-agent";
import { type Static, Type } from "typebox";
import { type DocxPatchSet, inspectDocx, inspectDocxReview, patchDocx } from "./docx.js";
import { composeDocx, docxComposeSchema } from "./docx-compose.js";
import { docxLayoutSchema, inspectDocxLayout, patchDocxLayout } from "./docx-layout.js";
import { exportOfficePdf } from "./office-export.js";
import { withFileMutationQueue } from "./output-path.js";
import {
	readDocxText,
	readPptxText,
	searchDocx,
	searchPptx,
	writeDocx,
	writePptx,
} from "./pandoc.js";
import { readPdfText, searchPdf } from "./pdf.js";
import { annotatePdf, listPdfComments, type PdfComment } from "./pdf-annotate.js";
import { inspectPptx, type PptxPatchSet, patchPptx } from "./pptx.js";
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
					"On a .pdf path (case-insensitive) with format omitted or pdf, defaults to search if query is present, otherwise read.",
			}),
		),
		view: Type.Optional(
			Type.Enum(["text", "formatting", "structure", "review", "comments"], {
				type: "string",
				description:
					"Office reads require an explicit view: DOCX text/formatting/structure/review, PPTX text/formatting, XLSX structure. PDF read defaults to text; comments returns the full unpaginated list, including sensitive authors, text, and reply links.",
			}),
		),
		path: Type.String({
			description:
				"Input document (shell for compose); Markdown for DOCX/PPTX write, workbook template for XLSX write, Office source with .docx, .pptx or .xlsx suffix (case-insensitive) for PDF export. Paths are absolute or relative to Pi's cwd; @ prefix allowed. PDF text read/search and new highlights require a regular PDF at most 32 MiB.",
			minLength: 1,
		}),
		output: Type.Optional(
			Type.String({
				description:
					"Required for write, patch, compose and export. Must not alias any input (including references, CSV and donor), except the primary input with overwrite_original=true where supported. Publishing replaces existing output. PDF export writes a persistent, potentially sensitive .pdf file.",
				minLength: 1,
			}),
		),
		export_backend: Type.Optional(
			Type.Enum(["libreoffice", "wordcraft", "gridcraft"], {
				type: "string",
				description:
					"PDF export only: wordcraft for DOCX, gridcraft for XLSX, libreoffice for DOCX/PPTX/XLSX. Defaults: WordCraft (strict) for DOCX, GridCraft (no disjoint print areas) for XLSX, LibreOffice for PPTX. POSIX fallback to LibreOffice only if the preferred CLI is missing and neither backend nor review was specified.",
			}),
		),
		wordcraft_review: Type.Optional(
			Type.Enum(["clean", "markup"], {
				type: "string",
				description:
					"Required with WordCraft; omit with LibreOffice. clean omits printed review markup; markup requests printed comments and revisions.",
			}),
		),
		query: Type.Optional(
			Type.String({
				description:
					"Required for search. Literal text for DOCX/PPTX; PDF uses a Unicode JavaScript regex per extracted line unless literal=true (max 8192 UTF-16 code units).",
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
				description:
					"DOCX text read/search extraction only: accept (default), reject (pre-edit text), or all (review spans and comments). Does not change revisions.",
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
						"DOCX tracked text patch; requires independently installed docxquisite on PATH. Output must be distinct unless overwrite_original=true. Omit dry_run even when false.",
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
				description:
					"Write CSV fields as text, or infer only empty, number, and boolean values; mapped cells intersecting formulas or merged ranges are rejected",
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
					"PDF patch: approximate highlights using LiteParse word boxes (no OCR); rejects unusable geometry and rotated target pages. Signature fields or a required password block PDF patching. Results give counts, pages and new ids, not text.",
			}),
		),
		pdf_comment_edits: Type.Optional(
			Type.Array(
				Type.Object(
					{
						id: Type.String({
							description: "Id from view=comments or a prior patch result",
							minLength: 1,
						}),
						comment: Type.String({ description: "Replacement comment text", minLength: 1 }),
					},
					{ additionalProperties: false },
				),
				{
					minItems: 1,
					maxItems: 100,
					description:
						"PDF patch: replace text on supported annotations, including replies and comments from other applications. Keeps author and geometry, strips rich formatting. Stale or unknown ids fail the whole call.",
				},
			),
		),
		xlsx_patches: Type.Optional(xlsxPatchesSchema),
		xlsx_formula: Type.Optional({
			...xlsxFormulaSchema,
			description:
				"Single XLSX formula target; use with sheet. Replaces any target value/formula and clears its cache, preserving style. Returns the normalized cell address.",
		}),
		xlsx_formulas: Type.Optional(
			Type.Array(xlsxFormulaSchema, {
				minItems: 1,
				maxItems: 1000,
				description:
					"One-sheet formula batch; use with sheet. Case-normalized cells must be unique. Returns normalized cells and formulaCount.",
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
						"Multi-worksheet formula batch; omit top-level sheet. 1–1000 total targets, unique case-normalized cells per sheet and unique resolved sheets (names case-insensitive). Returns sheets with normalized cells and counts, plus total formulaCount.",
				},
			),
		),
		xlsx_recalculate: Type.Optional(
			Type.Boolean({
				description:
					"Set true as the sole XLSX patch mode. Requires libreoffice on PATH; rejects external workbook links. Updates only formula caches with LibreOffice results, not Excel's. Reports formula counts, written and warnings, not formula text or values. Zero formulas leave output untouched (written=false).",
			}),
		),
		dry_run: Type.Optional(
			Type.Boolean({
				default: false,
				description:
					"Validate without publishing output; temporary files may be used; output still required. PDF dry runs return no new IDs. Allowed for DOCX compose, DOCX/PDF/PPTX/XLSX patch and XLSX write, except tracked_replace. Omit for export.",
			}),
		),
		overwrite_original: Type.Optional(
			Type.Boolean({
				default: false,
				description:
					"Allow intentional source replacement. DOCX patch (including tracked_replace), PPTX patch, XLSX write/patch only. Use the primary input path, not another hard-linked name.",
			}),
		),
		literal: Type.Optional(
			Type.Boolean({
				default: false,
				description: "Treat a PDF search query as literal text instead of a regular expression",
			}),
		),
		ignore_case: Type.Optional(
			Type.Boolean({ default: false, description: "Ignore case for DOCX, PDF or PPTX search" }),
		),
		ocr: Type.Optional(
			Type.Boolean({
				default: false,
				description:
					"PDF text read/search only: approximate English OCR with existing local Tesseract eng.traineddata (TESSDATA_PREFIX). Off by default.",
			}),
		),
		first_page: Type.Optional(
			Type.Integer({
				description:
					"First 1-based inclusive physical page for PDF text read/search; must not exceed last_page. Defaults to 1; maximum 100000",
				minimum: 1,
			}),
		),
		last_page: Type.Optional(
			Type.Integer({
				description:
					"Last 1-based inclusive physical page for PDF text read/search; must not precede first_page. Defaults to all remaining pages; maximum 100000",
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
				throw new Error(
					docx
						? "DOCX read requires view=text, view=formatting, view=structure, or view=review"
						: "PPTX read requires view=text or view=formatting",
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
			if (input.view !== "structure") throw new Error("XLSX read requires view=structure");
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
	if (input.view !== "text") throw new Error("PDF read requires view=text or view=comments");
	assertParameters(input, ["ocr", "first_page", "last_page"]);
}

export interface FillerResult {
	text: string;
	details: Record<string, unknown>;
}

function jsonResult(result: object): FillerResult {
	return { text: JSON.stringify(result, null, 2), details: result as Record<string, unknown> };
}

export async function executeFiller(
	request: FillerInput,
	cwd: string,
	signal?: AbortSignal,
): Promise<FillerResult> {
	if ((request.view as string | undefined) === "image") {
		throw new Error(
			"view=image has been removed; use a separate PDF viewer (export Office files to PDF first)",
		);
	}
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
				? `[PDF text truncated; selected pages ${result.firstPage}–${result.lastPage} are not fully shown. Reread from page ${result.continuationPage} with a smaller range; if one page still truncates, inspect it in a separate PDF viewer.]`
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
			"Read/search documents, write DOCX/PPTX from Markdown, patch Office files or PDF comments, compose DOCX templates, export Office files to PDF, and inspect/fill XLSX or edit formulas and recalculate caches.",
		promptSnippet: "Deterministic local DOCX, PDF, PPTX, and XLSX operations.",
		promptGuidelines: [
			"Use filler with only the fields for the chosen operation. For PDF text, pass just path with a .pdf suffix (case-insensitive); add query for search. Other formats and mutations require format and action. Prefer a distinct output and use dry_run where supported to validate a planned edit.",
			"Read views: DOCX text/formatting/structure/review; PPTX text/formatting; PDF text (default) or comments; XLSX structure only. Search: DOCX/PPTX/PDF with query and optional view=text. Omit view for write, patch, compose and export; all require output.",
			"PDF text extraction is lossy, with physical page boundaries. If truncated, reread from the indicated page with a smaller range; use a viewer if one page still truncates. Searches return bounded excerpts and total matching-line counts in details (also in truncation notices); narrow the query, or the PDF page range. PDF search times out after 30 seconds without partial results; a page range cannot bypass the input size cap. For scans, use ocr=true on a narrow range; it does not add a text layer or enable highlights.",
			"DOCX/PPTX text conversion uses pandoc (or Weavon as pandoc): DOCX uses Pandoc Markdown with smart typography disabled; PPTX uses GFM. Office search matches literal text line-by-line on converted Markdown. Prefer native patches to Markdown round-trips for existing layout.",
			"Write: DOCX/PPTX take Markdown at path with optional reference_docx/reference_pptx. XLSX takes a template at path plus source_csv, sheet and start_cell. No PDF write; use export for Office-to-PDF.",
			"Patch: DOCX takes exactly one of patches, docx_layout or tracked_replace; PPTX takes pptx_patches. XLSX takes exactly one mode: sheet + range + xlsx_patches; sheet + either xlsx_formula or xlsx_formulas; xlsx_formula_sheets without top-level sheet; or xlsx_recalculate=true. Do not mix modes.",
			"For docx_layout, discover original story indexes with view=structure; sectionReferences maps headers/footers to story parts. Follow nextOffset for structure and review; both can return fewer records than requested. Structure shows explicit properties and docDefaults, not effective styles. Review exposes bounded comment and anchor text, with limited legacy reply/resolution metadata. Render to check pagination.",
			"For a supported tracked edit in a near-final DOCX, prefer tracked_replace over conversion: one unique literal match in one main-document run. Complex revisions or structures can be refused; this is not general Word editing or a fidelity guarantee. Results give output and source/output hashes, not requested text, author or diagnostics. On a replacement failure, inspect any output before retrying.",
			"Compose DOCX with path as the shell and docx_compose for the donor and anchors, using an output distinct from both inputs. Keeps the cover prefix and final section; old ancillary parts may remain. Inspect before sharing; composition is not sanitization.",
			"PDF patch accepts pdf_comments (new native-text highlights) and/or pdf_comment_edits (replacement text) in one atomic output. Inspect approximate highlights locally. Read view=comments only when needed: it exposes the entire sensitive list. You can edit replies, not create them or delete comments.",
			"XLSX processing returns structural metadata, not existing cell, CSV, comment or formula contents. Do not read private workbook, CSV or PDF contents into model context just to fill, patch or export. Supplied formulas are visible tool input.",
			"Formula edits overwrite target values/formulas and clear target caches atomically, preserving styles; no fill-down, translation or evaluation. They request recalculation on open but other caches may be stale. Signed packages, shared/array/data-table formulas and ambiguous structures are refused. Review untrusted formulas before opening.",
			"Use format=pdf, action=export with an Office source and a distinct .pdf output. If WordCraft is needed, ask when the required wordcraft_review choice is unclear. Do not silently switch renderers after failure. Export reports the actual backend/version and pageCount, not document contents or renderer diagnostics; this does not prove coverage or fidelity.",
			"For visuals, export Office files first and use a separate local PDF viewer; verify any independent Chromium screenshot tool is available and the intended page fully loaded. Page numbers can differ from Office pages/slides. Treat exports as sensitive: review pagination, overflow and markup locally before sharing. LibreOffice may print hidden content; XLSX renderers can recalculate. Clean is not sanitization. Cleanup warnings mean private temporary files may remain.",
		],
		parameters: fillerSchema,
		async execute(_toolCallId, input, signal, _onUpdate, ctx: ExtensionContext) {
			const result = await executeFiller(input, ctx.cwd, signal);
			return { content: [{ type: "text", text: result.text }], details: result.details };
		},
	});
}
