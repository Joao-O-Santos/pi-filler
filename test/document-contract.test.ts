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
		/WordCraft \(strict\) for DOCX, GridCraft \(no disjoint print areas\) for XLSX, LibreOffice for PPTX.*only if the preferred CLI is missing and neither backend nor review was specified/,
	);
	for (const field of [props.first_page, props.last_page]) {
		assert.match(
			String(field.description),
			/1-based inclusive physical page for PDF text read\/search/,
		);
	}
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
		/Must not alias any input \(including references, CSV and donor\).*PDF export writes a persistent, potentially sensitive \.pdf file/,
	);
	assert.match(
		String(props.view.description),
		/Office reads require an explicit view.*full unpaginated list.*sensitive/,
	);
	assert.match(
		String(props.path.description),
		/\.docx, \.pptx or \.xlsx suffix \(case-insensitive\)/,
	);
	assert.match(
		String(props.dry_run.description),
		/without publishing output; temporary files may be used.*PDF dry runs return no new IDs/,
	);
	assert.match(
		String(props.value_mode.description),
		/intersecting formulas or merged ranges are rejected/,
	);
	assert.match(
		String(props.xlsx_formula.description),
		/Replaces any target value\/formula and clears its cache/,
	);
	assert.match(
		String(props.wordcraft_review.description),
		/Required with WordCraft; omit with LibreOffice.*clean omits.*markup requests/,
	);
	const layout = JSON.stringify(props.docx_layout);
	assert.match(layout, /240ths of a line/);
	assert.match(
		layout,
		/vertical\/legacy merges anywhere in the table.*reference-bearing rows rejected/,
	);
	assert.match(layout, /requires paragraphs, cloneRows or imageBounds/);
	assert.match(layout, /at least one formatting property besides from\/to/);
	assert.match(layout, /first cell must contain text/);
	assert.match(layout, /Resizes DrawingML pictures, not VML/);
	for (const requirement of [
		/verify any independent Chromium screenshot tool is available and the intended page fully loaded/,
		/Treat exports as sensitive: review pagination, overflow and markup locally before sharing/,
		/If WordCraft is needed, ask when the required wordcraft_review choice is unclear/,
		/Do not silently switch renderers after failure/,
		/actual backend\/version.*not document contents or renderer diagnostics.*does not prove coverage or fidelity/,
		/may print hidden content.*recalculate/,
		/docx_compose.*output distinct from both inputs.*not sanitization/,
		/docx_layout.*view=structure.*nextOffset.*not effective styles/,
		/matching-line counts in details/,
		/Office search matches literal text line-by-line on converted Markdown/,
	]) {
		assert.match(guidelines.join("\n"), requirement);
	}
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
