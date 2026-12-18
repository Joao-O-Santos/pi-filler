import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { copyFile, mkdir, mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test, { type TestContext } from "node:test";
import { PDFDocument, StandardFonts } from "@cantoo/pdf-lib";
import { DEFAULT_MAX_BYTES } from "@earendil-works/pi-coding-agent";
import { executeFiller } from "../src/index.js";
import { searchPdf } from "../src/pdf.js";

async function pdfFixture(t: TestContext, pages: string[][]) {
	const directory = await mkdtemp(join(tmpdir(), "pi-filler-pdf-search-"));
	t.after(() => rm(directory, { recursive: true, force: true }));
	const doc = await PDFDocument.create();
	const font = await doc.embedFont(StandardFonts.Helvetica);
	for (const lines of pages) {
		const page = doc.addPage([612, 792]);
		for (const [index, line] of lines.entries()) {
			page.drawText(line, { x: 30, y: 700 - index * 18, size: 10, font });
		}
	}
	const path = join(directory, "report.pdf");
	await writeFile(path, await doc.save());
	return { path, directory };
}

test("search helper counts all matches when line or byte budget admits no further excerpts", async (t) => {
	const dir = await mkdtemp(join(tmpdir(), "liteparse-mock-"));
	t.after(() => rm(dir, { recursive: true, force: true }));
	const pkg = join(dir, "node_modules", "@llamaindex", "liteparse");
	await mkdir(pkg, { recursive: true });
	await writeFile(
		join(pkg, "package.json"),
		JSON.stringify({ type: "module", exports: "./index.js" }),
	);
	await writeFile(
		join(pkg, "index.js"),
		`export class LiteParse { async parse() { return { totalPages: 1, pages: [{pageNum: 1, text: "hit one\\nhit two\\nhit three"}] }; } }`,
	);
	const helper = join(dir, "helper.mjs");
	await copyFile(new URL("../src/liteparse-helper.mjs", import.meta.url), helper);
	const path = join(dir, "input.pdf");
	await writeFile(path, "%PDF-synthetic");
	for (const [maxLines, maxBytes, text, truncatedBy] of [
		[1, 1000, "page 1: hit one", "lines"],
		[10, 1, "", "bytes"],
	] as const) {
		const output = execFileSync(process.execPath, [helper], {
			input: JSON.stringify({
				path,
				firstPage: 1,
				lastPage: 1,
				search: { query: "hit", maxLines, maxBytes },
			}),
		});
		assert.deepEqual(JSON.parse(output.toString()), {
			text,
			matchCount: 3,
			totalBytes: 49,
			truncatedBy,
		});
	}
});

test("PDF search matches extracted lines with literal, regex and case controls", async (t) => {
	const { path, directory } = await pdfFixture(t, [
		["Revenue Revenue", "Second Revenue line"],
		[],
		["Report.v2:123: lower revenue"],
	]);
	const exactCase = await searchPdf(path, "Revenue");
	assert.equal(exactCase.matchCount, 2, "count lines, not occurrences");
	assert.equal(exactCase.text, "page 1: Revenue Revenue\npage 1: Second Revenue line");
	const folded = await searchPdf(path, "revenue", { ignoreCase: true });
	assert.equal(folded.matchCount, 3);
	assert.match(folded.text, /\npage 3: Report\.v2:123: lower revenue$/);
	assert.equal((await searchPdf(path, "^Revenue.*Revenue$")).matchCount, 1);
	assert.equal((await searchPdf(path, "Report.v2")).matchCount, 1);
	assert.equal((await searchPdf(path, "Report.v2", { literal: true })).matchCount, 1);
	assert.equal((await searchPdf(path, "Report.*v2", { literal: true })).matchCount, 0);
	await assert.rejects(searchPdf(path, "[private synthetic query"), {
		message: "Invalid PDF search regular expression",
	});
	assert.equal((await searchPdf(path, "[", { literal: true })).matchCount, 0);
	assert.equal((await searchPdf(path, "^$", { firstPage: 2, lastPage: 2 })).matchCount, 0);
	const none = await executeFiller({ path, query: "absent" }, directory);
	assert.equal(none.text, "No matches found");
	assert.equal(none.details.matchCount, 0);
});

test("PDF search scans physical pages across batches and reports the full count after truncating", async (t) => {
	const { path, directory } = await pdfFixture(t, [
		...Array.from({ length: 100 }, () =>
			Array<string>(10).fill(`Needle ${"synthetic ".repeat(8)}text`),
		),
		["Needle on the last page"],
	]);
	const all = await executeFiller({ path, query: "Needle" }, directory);
	assert.equal(all.details.matchCount, 1001);
	assert.match(all.text, /PDF search output truncated; 1001 matching line\(s\) total/);
	assert.ok(Buffer.byteLength(all.text.split("\n\n")[0]) <= DEFAULT_MAX_BYTES);
	assert.equal((all.details.truncation as { truncatedBy: string }).truncatedBy, "bytes");
	assert.ok(!("content" in (all.details.truncation as object)));

	const last = await searchPdf(path, "Needle", { firstPage: 101 });
	assert.equal(last.text, "page 101: Needle on the last page");
	assert.equal(last.matchCount, 1);
	assert.equal((await searchPdf(path, "Needle", { lastPage: 2 })).matchCount, 20);
	assert.equal((await searchPdf(path, "Needle", { firstPage: 100, lastPage: 101 })).matchCount, 11);
	assert.equal((await searchPdf(path, "Needle", { firstPage: 102 })).matchCount, 0);
	await assert.rejects(searchPdf(path, "Needle", { lastPage: 100_001 }), /100000/);
});

test("PDF search aborts without letting a backtracking regex block the caller", async (t) => {
	const { path } = await pdfFixture(t, [["a".repeat(80)]]);
	assert.equal((await searchPdf(path, "^a{80}$")).matchCount, 1);
	const abort = new AbortController();
	const timer = setTimeout(() => abort.abort(), 500);
	try {
		await assert.rejects(searchPdf(path, "^(a+)+b$", { signal: abort.signal }), /aborted/);
	} finally {
		clearTimeout(timer);
	}
	assert.equal((await searchPdf(path, "aaa")).matchCount, 1);
});
