// biome-ignore-all format: fixture-heavy regression tests preserve readable shell and XML literals

import assert from "node:assert/strict";
import { chmod, mkdtemp, readFile, rm, stat, symlink, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { PDFDocument } from "@cantoo/pdf-lib";
import { unzipSync, zipSync } from "fflate";
import { inspectDocx, patchDocx } from "../src/docx.js";
import extension, { executeFiller, fillerSchema, normalizePath } from "../src/index.js";
import { readDocxText, searchDocx, writeDocx } from "../src/pandoc.js";
import { renderPdfPages, searchPdf } from "../src/pdf.js";
import { MissingExecutableError, runCommand } from "../src/process.js";

function xml(value: string): Uint8Array<ArrayBuffer> {
	return Uint8Array.from(new TextEncoder().encode(`<?xml version="1.0"?>${value}`));
}

async function writeFixture(path: string, wordPrefix = "w"): Promise<void> {
	const w = wordPrefix;
	const files = {
		"[Content_Types].xml": xml(
			'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
		),
		"word/document.xml": xml(
			`<${w}:document xmlns:${w}="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><${w}:body><${w}:p/><${w}:sectPr><${w}:pgSz ${w}:w="12240" ${w}:h="15840"/><${w}:pgMar ${w}:top="1440" ${w}:bottom="1440" ${w}:left="1440" ${w}:right="1440"/><${w}:lnNumType ${w}:restart="continuous"/><${w}:pgNumType ${w}:start="1" ${w}:fmt="decimal"/></${w}:sectPr></${w}:body></${w}:document>`,
		),
		"word/_rels/document.xml.rels": xml(
			'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="media/image.png" Type="image"/></Relationships>',
		),
		"word/media/image.png": Uint8Array.from([1, 2, 3]),
		"word/comments.xml": xml(
			`<${w}:comments xmlns:${w}="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><${w}:comment ${w}:id="0" ${w}:author="Alice"/></${w}:comments>`,
		),
		"docProps/core.xml": xml(
			'<props:coreProperties xmlns:props="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:d="http://purl.org/dc/elements/1.1/"><d:title>Original</d:title><d:creator>Alice</d:creator><props:lastModifiedBy>Bob</props:lastModifiedBy></props:coreProperties>',
		),
		"custom/unknown.bin": Uint8Array.from([9, 8, 7]),
	};
	await writeFile(path, zipSync(files));
}

async function makeScript(directory: string, name: string, body: string): Promise<void> {
	const path = join(directory, name);
	await writeFile(path, `#!/bin/sh\n${body}\n`);
	await chmod(path, 0o755);
}

async function fakeCommands(): Promise<{ directory: string; env: NodeJS.ProcessEnv }> {
	const directory = await mkdtemp(join(tmpdir(), "pi-filler-test-"));
	await makeScript(
		directory,
		"pdftotext",
		'printf "%s\\n" "$@" > "$PDFTOTEXT_LOG"\nprintf "first page\\nsecond page\\n"',
	);
	await makeScript(
		directory,
		"pdfgrep",
		'printf "%s\\n" "$@" > "$PDFGREP_LOG"\nprintf "fixture.pdf:2:Needle found\\n"',
	);
	await makeScript(
		directory,
		"pdftocairo",
		'printf "%s\\n" "$@" > "$PDFTOCAIRO_LOG"\nfor arg do prefix="$arg"; done\ntouch "$prefix-10.png" "$prefix-2.png"',
	);

	const pandoc = [
		'printf "%s\\n" "$@" > "$PANDOC_LOG"',
		'if [ "$PANDOC_FAIL" = "1" ]; then echo "pandoc failed: synthetic-content /private/source.md" >&2; exit 2; fi',
		'if [ "$1" = "--from=markdown-smart" ]; then',
		'  previous=""',
		'  for arg do',
		'    if [ "$previous" = "--output" ]; then output="$arg"; fi',
		'    previous="$arg"',
		"  done",
		'  if [ "$PANDOC_INVALID" = "1" ]; then',
		'    printf "not docx" > "$output"',
		"  else",
		'    cp "$PANDOC_DOCX_FIXTURE" "$output"',
		"  fi",
		'elif [ "$PANDOC_MATCH_LONG" = "1" ]; then',
		'  printf "needle "',
		'  head -c 60000 /dev/zero | tr "\\000" x',
		'  printf "\\nneedle short\\n"',
		'elif [ "$PANDOC_LONG" = "1" ]; then',
		'  head -c 60000 /dev/zero | tr "\\000" x',
		'  printf "\\nLate needle\\n"',
		"else",
		'  printf "# Heading\\nBody text\\nBody match\\n"',
		"fi",
	].join("\n");
	await makeScript(directory, "pandoc", pandoc);
	await makeScript(directory, "slow-command", "sleep 1");
	await makeScript(directory, "large-command", "head -c 200000 /dev/zero");

	const fixture = join(directory, "pandoc-output.docx");
	await writeFixture(fixture);
	return {
		directory,
		env: {
			...process.env,
			PATH: `${directory}:${process.env.PATH ?? ""}`,
			PANDOC_LOG: join(directory, "pandoc-args"),
			PANDOC_DOCX_FIXTURE: fixture,
			PDFTOTEXT_LOG: join(directory, "pdftotext-args"),
			PDFGREP_LOG: join(directory, "pdfgrep-args"),
			PDFTOCAIRO_LOG: join(directory, "pdftocairo-args"),
		},
	};
}

test("output queue rejects symlink loops without exposing local paths", { skip: process.platform === "win32" }, async (t) => {
	const dir = await mkdtemp(join(tmpdir(), "pi-filler-queue-"));
	t.after(() => rm(dir, { recursive: true, force: true }));
	const path = join(dir, "input.docx");
	const output = join(dir, "output.docx");
	await writeFixture(path);
	const original = await readFile(path);
	await symlink("output.docx", output);
	const patch = { format: "docx", action: "patch", path: "input.docx", output: "output.docx", patches: { margins: { top: 1000 } } } as const;
	await assert.rejects(executeFiller(patch, dir), { message: "Could not resolve output path for file mutation" });
	assert.deepEqual(await readFile(path), original);
	await rm(output);
	assert.equal((await executeFiller(patch, dir)).details.written, true);
});

test("extension registers one self-describing filler tool", () => {
	let registered:
		| {
				name?: string;
				description?: string;
				promptSnippet?: string;
				promptGuidelines?: string[];
		  }
		| undefined;
	extension({
		registerTool(definition: {
			name?: string;
			description?: string;
			promptSnippet?: string;
			promptGuidelines?: string[];
		}) {
			registered = definition;
		},
	} as never);
	assert.equal(registered?.name, "filler");
	assert.match(registered?.description ?? "", /^Work directly with local DOCX, PDF, PPTX, and XLSX files/);
	assert.match(registered?.promptSnippet ?? "", /^Work directly with local DOCX, PDF, PPTX, and XLSX files/);
	assert.ok(registered?.promptGuidelines?.every((guideline) => guideline.trim().length > 0));
	assert.ok(registered?.promptGuidelines?.some((guideline) => /ordinary PDF text read.*add query for search/.test(guideline)));
	assert.ok(registered?.promptGuidelines?.some((guideline) => /XLSX search is unsupported/.test(guideline)));
	assert.ok(registered?.promptGuidelines?.some((guideline) => /DOCX, PPTX, or PDF/.test(guideline)));
	assert.ok(registered?.promptGuidelines?.some((guideline) => /PPTX text replacements/.test(guideline)));
	const properties = fillerSchema.properties as unknown as Record<
		string,
		Record<string, unknown>
	>;
	assert.match(String(properties.format?.description), /target format/);
	assert.match(String(properties.path?.description), /Markdown source.*PPTX/);
	assert.match(String(properties.output?.description), /output directory\/PNG prefix/);
	assert.match(String(properties.query?.description), /PPTX/);
	assert.match(String(properties.pptx_patches?.description), /targeted text/);
	assert.match(String(properties.reference_pptx?.description), /Reference PPTX/);
	assert.match(String(properties.start_cell?.description), /A1 notation/);
	assert.match(String(properties.range?.description), /A1 notation/);
	assert.match(String(properties.column_map?.description), /ordinals.*headers/);
	assert.match(String(properties.first_page?.description), /1-based inclusive/);
	assert.match(String(properties.first_page?.description), /DOCX\/PPTX\/XLSX image read/);
	assert.match(String(properties.last_page?.description), /all remaining pages.*100000/);
	assert.ok(registered?.promptGuidelines?.some((guideline) => /LiteParse without OCR.*physical pages.*original pagination/.test(guideline)));
	assert.ok(registered?.promptGuidelines?.some((guideline) => /reread from its indicated page.*single page truncates/.test(guideline)));
	assert.match(String(properties.dry_run?.description), /output remains required/);
	assert.ok(registered?.promptGuidelines?.some((guideline) => /XLSX structure or image/.test(guideline)));
	assert.ok(
		registered?.promptGuidelines?.some(
			(guideline) => /XLSX images render workbook print pages.*first_page.*last_page/.test(guideline),
		),
	);
	assert.ok(registered?.promptGuidelines?.some((guideline) => /column_map.*ordinals.*headers/.test(guideline)));
	assert.ok(
		registered?.promptGuidelines?.some((guideline) =>
			/without inspecting CSV or cell contents.*do not read those contents into model context/.test(
				guideline,
			),
		),
	);
	assert.ok(
		registered?.promptGuidelines?.some((guideline) =>
			/DOCX\/PPTX search may.*PDF text may be truncated/.test(guideline),
		),
	);
	assert.equal(properties.track_changes?.default, "accept");
	assert.ok(registered?.promptGuidelines?.some((guideline) => /track_changes defaults to accept/.test(guideline)));
	assert.ok(registered?.promptGuidelines?.some((guideline) => /DOCX uses Pandoc Markdown/.test(guideline)));
	assert.equal(properties.has_header?.default, true);
	assert.equal(properties.value_mode?.default, "text");
});

test("schema enums stay provider-compatible and optional fields stay optional", () => {
	const schema = JSON.parse(JSON.stringify(fillerSchema));
	assert.deepEqual(schema.required, ["path"]);
	const properties = schema.properties;
	const enums = [
		properties.format, properties.action, properties.view,
		properties.track_changes, properties.value_mode,
		properties.patches.properties.page.properties.orientation,
		properties.patches.properties.lineNumbering.properties.mode,
		properties.xlsx_patches.properties.alignment.properties.horizontal,
		properties.xlsx_patches.properties.alignment.properties.vertical,
		properties.xlsx_patches.properties.border.properties.style,
	];
	for (const value of enums) {
		assert.equal(value.type, "string");
		assert.ok(value.enum.length > 0);
		assert.ok(value.enum.every((item: unknown) => typeof item === "string"));
		assert.equal(value.anyOf, undefined);
		assert.equal(value.oneOf, undefined);
	}
});

test("reports missing executables clearly", async () => {
	await assert.rejects(
		() => runCommand("pi-filler-command-that-does-not-exist", []),
		(error: unknown) =>
			error instanceof MissingExecutableError && /available on PATH/.test(error.message),
	);
});

test("bounds and times out external commands", async () => {
	const { env } = await fakeCommands();
	await assert.rejects(
		() => runCommand("large-command", [], { env, maxBufferBytes: 1024 }),
		/exceeded/,
	);
	await assert.rejects(
		() => runCommand("slow-command", [], { env, timeoutMs: 10 }),
		/timed out/,
	);
	const controller = new AbortController();
	controller.abort();
	await assert.rejects(
		() => runCommand("slow-command", [], { env, signal: controller.signal }),
		/aborted/,
	);
});

test("normalizes relative and @ paths", () => {
	assert.equal(
		normalizePath("@docs/input.pdf", "/work/project"),
		"/work/project/docs/input.pdf",
	);
	assert.equal(normalizePath("/tmp/input.pdf", "/work/project"), "/tmp/input.pdf");
});

test("runs deterministic PDF commands", async () => {
	const { directory, env } = await fakeCommands();
	const input = join(directory, "fixture.pdf");
	await writeFile(input, "not a real PDF");

	const search = await searchPdf(input, "Needle", {
		env,
		literal: true,
		ignoreCase: true,
	});
	assert.equal(search.matchCount, 1);
	assert.equal(search.text, "page 2: Needle found");
	const searchArgs = await readFile(env.PDFGREP_LOG ?? "", "utf8");
	assert.match(searchArgs, /--page-number/);
	assert.match(searchArgs, /--ignore-case/);

	const stale = join(directory, "render-99.png");
	await writeFile(stale, "stale");
	const images = await renderPdfPages(input, join(directory, "render"), {}, { env });
	assert.deepEqual(images, [join(directory, "render-2.png"), join(directory, "render-10.png")]);
	assert.equal(await statSafe(stale), false);
	assert.match(await readFile(env.PDFTOCAIRO_LOG ?? "", "utf8"), /-png/);
});

test("defaults PDF reads and searches without changing explicit routing", async (t) => {
	const { directory, env } = await fakeCommands();
	t.after(() => rm(directory, { recursive: true, force: true }));
	const pdf = await PDFDocument.create();
	pdf.addPage();
	pdf.addPage();
	const bytes = await pdf.save();
	for (const name of ["fixture.PDF", "fixture.pdf", "fixture.bin"]) await writeFile(join(directory, name), bytes);
	const keys = ["PATH", "PDFTOTEXT_LOG", "PDFGREP_LOG"];
	const previous = Object.fromEntries(keys.map(key => [key, process.env[key]]));
	try {
		for (const key of keys) process.env[key] = env[key];
		for (const request of [
			{ path: "@fixture.PDF", first_page: 2, last_page: 2 },
			{ path: "fixture.PDF", action: "read" as const },
			{ path: "fixture.PDF", format: "pdf" as const },
			{ path: "fixture.bin", format: "pdf" as const, action: "read" as const },
			{ path: "fixture.pdf", format: "pdf" as const, action: "read" as const, view: "text" as const },
		]) {
			const result = await executeFiller(request, directory);
			assert.match(result.text, /## Physical page 2/);
			assert.equal(result.details.pagination, "original");
			assert.equal(result.details.totalPages, 2);
		}
		const search = await executeFiller({ path: "fixture.PDF", query: "Needle", literal: true, ignore_case: true, first_page: 2, last_page: 3 }, directory);
		assert.equal(search.text, "page 2: Needle found");
		assert.equal(search.details.matchCount, 1);
		assert.match(await readFile(env.PDFGREP_LOG ?? "", "utf8"), /--ignore-case/);
		assert.equal((await executeFiller({ format: "pdf", action: "search", path: "fixture.pdf", query: "Needle" }, directory)).text, search.text);
		for (const request of [
			{ path: "fixture.docx" },
			{ path: "fixture.docx", action: "read" as const },
			{ path: "fixture.pdf", action: "patch" as const, output: "out.pdf" },
			{ path: "fixture.pdf", action: "export" as const, output: "out.pdf" },
			{ path: "fixture.pdf", action: "write" as const, output: "out.pdf" },
			{ path: "fixture.pdf", format: "docx" as const },
		]) await assert.rejects(executeFiller(request, directory), /format and action are required/);
		await assert.rejects(executeFiller({ path: "fixture.pdf", query: "" }, directory), /search requires query/);
		await assert.rejects(executeFiller({ path: "fixture.pdf", literal: true }, directory), /does not accept literal/);
		await assert.rejects(executeFiller({ path: "fixture.pdf", action: "read", query: "Needle" }, directory), /does not accept query/);
		await assert.rejects(executeFiller({ path: "fixture.pdf", query: "Needle", view: "image" }, directory), /search requires/);
		await assert.rejects(executeFiller({ path: "fixture.pdf", first_page: 3, last_page: 2 }, directory), /first_page cannot/);
	} finally {
		for (const [key, value] of Object.entries(previous)) {
			if (value === undefined) delete process.env[key];
			else process.env[key] = value;
		}
	}
});

test("reads and searches DOCX through full Pandoc output", async () => {
	const { directory, env } = await fakeCommands();
	const input = join(directory, "fixture.docx");
	await writeFile(input, "fake docx");

	const text = await readDocxText(input, { env });
	assert.equal(text.text, "# Heading\nBody text\nBody match\n");
	assert.match(await readFile(env.PANDOC_LOG ?? "", "utf8"), /--to=markdown-smart\n--track-changes=accept/);
	await readDocxText(input, { env, trackChanges: "all" });
	assert.match(await readFile(env.PANDOC_LOG ?? "", "utf8"), /--track-changes=all/);
	await searchDocx(input, "match", { env, trackChanges: "reject" });
	assert.match(await readFile(env.PANDOC_LOG ?? "", "utf8"), /--track-changes=reject/);
	const search = await searchDocx(input, "match", { env });
	assert.equal(search.matchCount, 1);
	assert.equal(search.text, "line 3: Body match");
	const late = await searchDocx(input, "needle", {
		env: { ...env, PANDOC_LONG: "1" },
		ignoreCase: true,
	});
	assert.equal(late.matchCount, 1);
	assert.equal(late.text, "line 2: Late needle");
});

test("reports truncated matching lines through DOCX and PPTX search", async (t) => {
	const { directory, env } = await fakeCommands();
	t.after(() => rm(directory, { recursive: true, force: true }));
	const keys = ["PATH", "PANDOC_LOG", "PANDOC_MATCH_LONG"];
	const previous = Object.fromEntries(keys.map((key) => [key, process.env[key]]));
	try {
		process.env.PATH = env.PATH;
		process.env.PANDOC_LOG = env.PANDOC_LOG;
		process.env.PANDOC_MATCH_LONG = "1";
		for (const format of ["docx", "pptx"] as const) {
			const search = (query: string) => executeFiller({ format, action: "search", path: `fixture.${format}`, query }, directory);
			const result = await search("needle");
			assert.equal(result.details.matchCount, 2);
			assert.equal((result.details.truncation as { truncated: boolean }).truncated, true);
			assert.equal((result.details.truncation as { content: string }).content, "");
			assert.match(result.text, /Search output truncated.*2 matching line/);
			assert.doesNotMatch(result.text, /No matches found/);
			assert.equal((await search("absent")).text, "No matches found");
			assert.equal((await search("short")).text, "line 2: needle short");
		}
	} finally {
		for (const [key, value] of Object.entries(previous)) {
			if (value === undefined) delete process.env[key];
			else process.env[key] = value;
		}
	}
});

test("writes and validates transactional DOCX output", async () => {
	const { directory, env } = await fakeCommands();
	const source = join(directory, "source.md");
	const output = join(directory, "nested", "result.docx");
	const reference = join(directory, "reference.docx");
	await writeFile(source, "# Source\n\nContent\n");
	await writeFile(reference, "reference");

	await writeDocx(source, output, { env, referenceDocx: reference });
	assert.equal((await inspectDocx(output)).metadata.title, "Original");
	const args = await readFile(env.PANDOC_LOG ?? "", "utf8");
	assert.match(args, /--from=markdown-smart/);
	assert.match(args, /--reference-doc/);
	assert.match(args, /source\.md/);

	const invalid = join(directory, "invalid.docx");
	await assert.rejects(
		() => writeDocx(source, invalid, { env: { ...env, PANDOC_INVALID: "1" } }),
		/Invalid DOCX ZIP/,
	);
	assert.equal(await statSafe(invalid), false);
});

test("routes DOCX generation and patches transactionally through filler", async (t) => {
	const { directory, env } = await fakeCommands();
	t.after(() => rm(directory, { recursive: true, force: true }));
	const source = join(directory, "source.md");
	const output = join(directory, "nested", "generated.docx");
	const patched = join(directory, "patched.docx");
	const fixture = env.PANDOC_DOCX_FIXTURE ?? "";
	const originalFixture = await readFile(fixture);
	await writeFile(source, "# Source\n\nUnchanged content\n");
	const keys = ["PATH", "PANDOC_LOG", "PANDOC_DOCX_FIXTURE", "PANDOC_INVALID"];
	const previous = Object.fromEntries(keys.map(key => [key, process.env[key]]));
	try {
		for (const key of keys) {
			if (env[key] === undefined) delete process.env[key];
			else process.env[key] = env[key];
		}
		delete process.env.PANDOC_INVALID;
		for (const reference of [fixture, undefined]) {
			const result = await executeFiller({format:"docx",action:"write",path:source,output,reference_docx:reference}, directory);
			assert.equal(result.details.output, output);
			assert.equal((await inspectDocx(output)).metadata.title, "Original");
			const args = await readFile(env.PANDOC_LOG ?? "", "utf8");
			assert.match(args, /--from=markdown-smart/);
			assert.equal(args.includes("--reference-doc"), reference !== undefined);
			if (reference) assert.ok(args.includes(`--reference-doc\n${reference}\n`));
		}
		const priorOutput = await readFile(output);
		const patch = await executeFiller({format:"docx",action:"patch",path:output,output:patched,patches:{metadata:{title:"Routed title"},margins:{top:720}}},directory);
		assert.equal(patch.details.written,true);
		const inspected = await inspectDocx(patched);
		assert.equal(inspected.metadata.title,"Routed title");
		assert.equal(inspected.margins.top,720);
		assert.deepEqual(await readFile(output),priorOutput);
		process.env.PANDOC_INVALID = "1";
		await assert.rejects(executeFiller({format:"docx",action:"write",path:source,output},directory),/Invalid DOCX ZIP/);
		assert.deepEqual(await readFile(output),priorOutput);
		assert.deepEqual(await readFile(fixture),originalFixture);
		assert.equal(await readFile(source,"utf8"),"# Source\n\nUnchanged content\n");
	} finally {
		for (const [key, value] of Object.entries(previous)) {
			if (value === undefined) delete process.env[key];
			else process.env[key] = value;
		}
	}
});

test("reports Pandoc failures and rejects identical DOCX paths", async () => {
	const { directory, env } = await fakeCommands();
	const source = join(directory, "source.md");
	await writeFile(source, "content");
	await assert.rejects(
		() =>
			writeDocx(source, join(directory, "out.docx"), {
				env: { ...env, PANDOC_FAIL: "1" },
			}),
		{ message: "pandoc exited with code 2" },
	);
	await assert.rejects(
		() =>
			executeFiller(
				{ format: "docx", action: "write", path: source, output: source },
				directory,
			),
		/DOCX write output must differ from input/,
	);
});

test("patches alternate-prefix DOCX and preserves unknown parts", async () => {
	const directory = await mkdtemp(join(tmpdir(), "pi-filler-ooxml-"));
	const input = join(directory, "input.docx");
	const output = join(directory, "output.docx");
	await writeFixture(input, "x");

	const before = await inspectDocx(input);
	assert.equal(before.page.width, 12240);
	assert.equal(before.lineNumbering.mode, "continuous");
	assert.equal(before.metadata.title, "Original");

	const patch = {
		page: { orientation: "landscape" as const, width: 15840, height: 12240 },
		margins: { top: 720, bottom: 720 },
		lineNumbering: { mode: "newSection" as const, start: 1, count_by: 5 },
		pageNumbering: { start: 3, format: "upperRoman" },
		clearCoreMetadata: true,
		metadata: { title: "Changed" },
	};
	const dry = await patchDocx(input, output, patch, true);
	assert.equal(dry.written, false);
	assert.equal(await statSafe(output), false);

	const result = await patchDocx(input, output, patch);
	assert.equal(result.written, true);
	assert.deepEqual(await unzipUnknown(output), [9, 8, 7]);
	const after = await inspectDocx(output);
	assert.equal(after.page.orientation, "landscape");
	assert.equal(after.lineNumbering.mode, "newSection");
	assert.equal(after.lineNumbering.count_by, 5);
	assert.equal(after.metadata.title, "Changed");
	assert.equal(after.metadata.creator, "");
	assert.equal(after.metadata.lastModifiedBy, "");
});

test("validates every internal relationship target", async () => {
	const directory = await mkdtemp(join(tmpdir(), "pi-filler-rels-"));
	const input = join(directory, "broken.docx");
	await writeFixture(input);
	const files = unzipSync(new Uint8Array(await readFile(input)));
	files["word/_rels/header1.xml.rels"] = xml(
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="media/missing.png" Type="image"/></Relationships>',
	);
	await writeFile(input, zipSync(files));
	await assert.rejects(() => inspectDocx(input), /relationship target is missing/);
});

test("rejects invalid packages and unsupported combinations", async () => {
	const directory = await mkdtemp(join(tmpdir(), "pi-filler-invalid-"));
	await writeFile(join(directory, "bad.docx"), "not zip");
	await assert.rejects(() => inspectDocx(join(directory, "bad.docx")), /Invalid DOCX ZIP/);

	const pdf = join(directory, "fixture.pdf");
	await writeFile(pdf, "not a real PDF");
	await assert.rejects(
		() => executeFiller({ format: "pdf", action: "write", path: pdf }, directory),
		/PDF write operations are not supported/,
	);
	await assert.rejects(
		() => executeFiller({ format: "pdf", action: "read", path: pdf, view: "formatting" }, directory),
		/PDF read requires view=text, view=image, or view=comments/,
	);
});

async function statSafe(path: string): Promise<boolean> {
	try {
		await stat(path);
		return true;
	} catch {
		return false;
	}
}

async function unzipUnknown(path: string): Promise<number[]> {
	const bytes = new Uint8Array(await readFile(path));
	return Array.from(unzipSync(bytes)["custom/unknown.bin"]);
}
