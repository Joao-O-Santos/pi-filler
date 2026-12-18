import assert from "node:assert/strict";
import { mkdtemp, rm, truncate, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { PDFDocument, StandardFonts } from "@cantoo/pdf-lib";
import { extractLiteParse } from "../src/liteparse.js";

test("LiteParse extracts physical pages including empty pages", async () => {
	const dir = await mkdtemp(join(tmpdir(), "liteparse-test-"));
	try {
		const pdf = await PDFDocument.create();
		const font = await pdf.embedFont(StandardFonts.Helvetica);
		pdf.addPage().drawText("Synthetic first page", { font });
		pdf.addPage();
		pdf.addPage().drawText("Synthetic third page", { font });
		const path = join(dir, "synthetic.pdf");
		await writeFile(path, await pdf.save());
		const result = await extractLiteParse(path, { firstPage: 2, lastPage: 4 });
		assert.equal(result.totalPages, 3);
		assert.deepEqual(
			result.pages.map((p) => p.pageNum),
			[2, 3],
		);
		assert.equal(result.pages[0].text, "");
		assert.equal(result.pages[0].markdown, "");
		assert.match(result.pages[1].text, /Synthetic third page/);
		assert.match(result.pages[1].markdown, /Synthetic third page/);
		assert.deepEqual((await extractLiteParse(path, { firstPage: 4, lastPage: 4 })).pages, []);
		const controller = new AbortController();
		controller.abort();
		await assert.rejects(
			extractLiteParse(path, { firstPage: 1, lastPage: 1, signal: controller.signal }),
			/aborted/,
		);
		const running = new AbortController();
		const pending = extractLiteParse(path, { firstPage: 1, lastPage: 3, signal: running.signal });
		setTimeout(() => running.abort(), 5);
		await assert.rejects(pending, /aborted/);
		assert.equal((await extractLiteParse(path, { firstPage: 1, lastPage: 1 })).pages.length, 1);
		await assert.rejects(extractLiteParse(path, { firstPage: 0, lastPage: 1 }), /Invalid/);
		await assert.rejects(extractLiteParse(path, { firstPage: 1, lastPage: 101 }), /Invalid/);
		await truncate(path, 32 * 1024 * 1024 + 1);
		await assert.rejects(
			extractLiteParse(path, { firstPage: 1, lastPage: 1 }),
			/PDF extraction failed/,
		);
		await writeFile(path, "private synthetic invalid pdf content");
		await assert.rejects(
			extractLiteParse(path, { firstPage: 1, lastPage: 1 }),
			(error: Error) => !error.message.includes(path) && !error.message.includes("private"),
		);
	} finally {
		await rm(dir, { recursive: true, force: true });
	}
});
