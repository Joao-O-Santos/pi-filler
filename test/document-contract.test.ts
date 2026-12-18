import assert from "node:assert/strict";
import { rm } from "node:fs/promises";
import { join } from "node:path";
import test from "node:test";
import extension, { executeFiller, fillerSchema } from "../src/index.js";
import { directory, documentAt, fixture, p } from "./docx-edit-fixture.js";

test("new operation contract rejects irrelevant fields before file access and advertises units/limitations", async () => {
	const bad = [
		{ format: "docx", action: "export", output: "x.pdf" },
		{ format: "pdf", action: "export", output: "x.pdf", view: "text" },
		{ format: "pdf", action: "export", output: "x.pdf", dry_run: false },
		{
			format: "pdf",
			action: "compose",
			output: "x.pdf",
			docx_compose: { body_path: "b", replace_from: "x" },
		},
		{
			format: "docx",
			action: "compose",
			output: "x",
			docx_compose: { body_path: "b", replace_from: "x" },
			overwrite_original: true,
		},
		{
			format: "docx",
			action: "patch",
			output: "x",
			patches: { clearCoreMetadata: true },
			docx_layout: { paragraphs: [{ from: 1, size: 11 }] },
		},
		{ format: "docx", action: "read", view: "text", structure_limit: 1 },
		{ format: "pdf", action: "read", view: "structure" },
	];
	for (const value of bad)
		await assert.rejects(
			executeFiller({ path: "/nonexistent", ...value } as never, "/"),
			(error) => !String(error).includes("ENOENT"),
		);
	let guidelines: string[] = [];
	extension({
		registerTool(tool: { promptGuidelines: string[] }) {
			guidelines = tool.promptGuidelines;
		},
	} as never);
	const props = fillerSchema.properties as unknown as Record<string, Record<string, unknown>>;
	assert.match(
		String(props.export_backend.description),
		/DOCX prefers wordcraft.*XLSX prefers gridcraft.*disjoint.*PPTX uses libreoffice.*Explicit choices never fall back/,
	);
	assert.match(String(props.wordcraft_review.description), /ask if unclear/);
	for (const field of [props.first_page, props.last_page]) {
		assert.match(
			String(field.description),
			/1-based inclusive physical page for PDF text read\/search/,
		);
	}
	assert.match(String(props.xlsx_recalculate.description), /unless overwrite_original/);
	assert.match(
		String(props.xlsx_recalculate.description),
		/zero formulas written is false.*output is untouched/,
	);
	assert.match(
		String(props.column_map.description),
		/Selected CSV.*ordinals.*headers.*Positive decimal keys without leading zeros.*has_header=true.*unique CSV headers/,
	);
	assert.match(
		String(props.sheet.description),
		/case-sensitive.*write\/format patch.*case-insensitive.*formula/,
	);
	assert.match(
		String(props.output.description),
		/distinct from every input.*PDF export writes a persistent, potentially sensitive \.pdf file/,
	);
	assert.match(String(props.view.description), /full unpaginated list.*sensitive/);
	assert.match(
		String(props.wordcraft_review.description),
		/only when.*If needed.*explicit review request prevents LibreOffice fallback/,
	);
	for (const requirement of [
		/column_map.*selected CSV ordinals.*Positive decimal keys without leading zeros.*has_header=true.*case-sensitive.*case-insensitive/,
		/separate Chromium web screenshot tool only after independently verifying its availability and that the intended PDF page is fully loaded/,
		/Office documents, explicitly export to PDF first.*persists.*sensitive content.*Pagination depends on the export backend/,
		/Listing returns the full unpaginated list.*sensitive/,
		/xlsx_recalculate.*Check written: zero formulas leave output untouched/,
		/action export.*when WordCraft is used, ask.*wordcraft_review.*clean.*markup/,
		/XLSX prefers GridCraft, which rejects disjoint print areas; PPTX uses LibreOffice/,
		/fallback is only for a missing CLI.*no explicit backend or review request.*Do not silently retry/,
		/actual backend\/version.*not document contents or XLSX diagnostics.*does not guarantee content coverage/,
		/may print hidden content.*recalculate formulas.*Do not read private workbook.*Review the PDF locally/,
		/Output must not alias any input.*references and CSV/,
		/docx_compose/,
		/docx_layout/,
		/240ths/,
		/effective inherited appearance/,
		/vertical\/legacy merges/,
		/overflow/,
	])
		assert.ok(
			guidelines.some((line) => requirement.test(line)),
			String(requirement),
		);
});

test("the schema omits image view and legacy requests fail before file access", async () => {
	assert.deepEqual(fillerSchema.properties.view.enum, [
		"text",
		"formatting",
		"structure",
		"review",
		"comments",
	]);
	for (const fields of [
		{ path: "missing.pdf" },
		...(["docx", "pptx", "xlsx"] as const).map((format) => ({
			format,
			action: "read",
			path: `missing.${format}`,
		})),
	]) {
		await assert.rejects(
			executeFiller({ ...fields, view: "image", output: "out" } as never, "/"),
			/view=image has been removed.*separate PDF viewer.*export Office files to PDF first/,
		);
	}
});

test("export backend and review selection reject unsupported calls before file access", async () => {
	const pdf = {
		format: "pdf",
		action: "export",
		path: "/missing.docx",
		output: "out.pdf",
	} as const;
	for (const [fields, reason] of [
		[{ export_backend: "unknown" }, /export_backend must be/],
		[{ export_backend: "wordcraft" }, /requires wordcraft_review/],
		[{ export_backend: "wordcraft", wordcraft_review: "invalid" }, /requires wordcraft_review/],
		[
			{ export_backend: "wordcraft", wordcraft_review: "clean", path: "/missing.xlsx" },
			/requires DOCX/,
		],
		[
			{ export_backend: "wordcraft", wordcraft_review: "markup", path: "/missing.pptx" },
			/requires DOCX/,
		],
		[{ wordcraft_review: "invalid" }, /requires wordcraft_review/],
		[{ export_backend: "gridcraft" }, /requires XLSX/],
		[{ export_backend: "gridcraft", path: "/missing.pptx" }, /requires XLSX/],
		[
			{ export_backend: "libreoffice", wordcraft_review: "clean" },
			/requires DOCX export with default backend or WordCraft/,
		],
		[
			{ path: "/missing.xlsx", wordcraft_review: "clean" },
			/requires DOCX export with default backend or WordCraft/,
		],
		[
			{ action: "read", view: "text", output: undefined, export_backend: "libreoffice" },
			/does not accept export_backend/,
		],
		[
			{ format: "xlsx", action: "patch", xlsx_recalculate: true, export_backend: "wordcraft" },
			/does not accept export_backend/,
		],
		[
			{
				format: "docx",
				action: "read",
				view: "text",
				output: undefined,
				wordcraft_review: "clean",
			},
			/does not accept wordcraft_review/,
		],
	] as const) {
		await assert.rejects(executeFiller({ ...pdf, ...fields } as never, "/"), reason);
	}
});

test("DOCX and PPTX share the optional core metadata contract", () => {
	const { patches, pptx_patches } = fillerSchema.properties;
	const metadata = patches.properties.metadata;
	assert.deepEqual(metadata, pptx_patches.properties.metadata);
	assert.deepEqual(JSON.parse(JSON.stringify(metadata)), {
		type: "object",
		properties: Object.fromEntries(
			["title", "subject", "creator", "keywords", "description", "lastModifiedBy"].map((field) => [
				field,
				{ type: "string" },
			]),
		),
		additionalProperties: false,
		description: "Common docProps/core.xml metadata fields",
		minProperties: 1,
	});
	assert.match(
		JSON.stringify(patches.properties.clearCoreMetadata),
		/not comment or revision authors/,
	);
	assert.match(
		JSON.stringify(pptx_patches.properties.clearCoreMetadata),
		/Clear common core metadata fields/,
	);
});

test("DOCX and PPTX validate by operation before resolving paths", async () => {
	for (const [fields, message] of [
		[
			{
				format: "docx",
				action: "read",
				view: "formatting",
				review_offset: 0,
				track_changes: "all",
			},
			"DOCX read does not accept track_changes",
		],
		[
			{
				format: "docx",
				action: "read",
				view: "formatting",
				review_offset: 0,
				track_changes: undefined,
			},
			"DOCX read does not accept review_offset",
		],
		[
			{ format: "pptx", action: "write", output: "out.pptx", dry_run: false },
			"PPTX write does not accept dry_run",
		],
		[
			{ format: "pptx", action: "search", query: "needle", track_changes: "all" },
			"PPTX search does not accept track_changes",
		],
		[
			{ format: "docx", action: "patch", output: "out.docx", tracked_replace: {}, dry_run: false },
			"DOCX patch does not accept dry_run",
		],
	] as const) {
		await assert.rejects(executeFiller({ ...fields, path: "@" } as never, "/"), { message });
	}
});

test("document operations route structure, layout and composition through the tool", async (t) => {
	const dir = await directory();
	t.after(() => rm(dir, { recursive: true, force: true }));
	const shell = join(dir, "shell.docx"),
		donor = join(dir, "body.docx"),
		shaped = join(dir, "shaped.docx"),
		output = join(dir, "output.docx");
	await fixture(shell, p("Shell") + p("REPLACE"));
	await fixture(donor, p("Body"));
	const audit = await executeFiller(
		{ format: "docx", action: "read", view: "structure", path: shell, structure_limit: 1 },
		dir,
	);
	assert.equal(JSON.parse(audit.text).parts[0].paragraphs.length, 1);
	await executeFiller(
		{
			format: "docx",
			action: "patch",
			path: donor,
			output: shaped,
			docx_layout: { paragraphs: [{ from: 1, size: 12 }] },
		},
		dir,
	);
	assert.match(await documentAt(shaped), /w:sz w:val="24"/);
	const composed = await executeFiller(
		{
			format: "docx",
			action: "compose",
			path: shell,
			output,
			docx_compose: { body_path: shaped, replace_from: "REPLACE" },
		},
		dir,
	);
	assert.equal(composed.details.insertedElements, 1);
	assert.match(await documentAt(output), />Body</);
});
