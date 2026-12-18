import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { chmod, copyFile, mkdtemp, rm, truncate, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { PDFDocument, StandardFonts } from "@cantoo/pdf-lib";
import { executeFiller } from "../src/index.js";
import { extractLiteParse, searchLiteParse } from "../src/liteparse.js";

test("PDF input size and nonregular files fail without exposing paths", async (t) => {
	const dir = await mkdtemp(join(tmpdir(), "liteparse-input-"));
	t.after(() => rm(dir, { recursive: true, force: true }));
	const path = join(dir, "private-synthetic.pdf");
	await writeFile(path, "%PDF-");
	await truncate(path, 32 * 1024 * 1024 + 1);
	for (const operation of [
		() => extractLiteParse(path, { firstPage: 1, lastPage: 1 }),
		() => searchLiteParse(path, "test", {}),
	]) {
		await assert.rejects(operation(), {
			message: "PDF input exceeds 32 MiB; use a smaller PDF file",
		});
	}
	if (process.platform !== "win32") {
		const fifo = join(dir, "private-fifo.pdf");
		execFileSync("mkfifo", [fifo]);
		const start = Date.now();
		await assert.rejects(searchLiteParse(fifo, "test", {}), { message: "PDF search failed" });
		assert.ok(Date.now() - start < 5000);
	}
});

test("PDF viewing batches pages and reports bounded output", async () => {
	const dir = await mkdtemp(join(tmpdir(), "liteparse-view-"));
	try {
		const pdf = await PDFDocument.create();
		const font = await pdf.embedFont(StandardFonts.Helvetica);
		for (let i = 1; i <= 101; i++) {
			pdf.addPage().drawText(`Synthetic page ${i}`, { font });
		}
		await writeFile(join(dir, "pages.pdf"), await pdf.save());
		const all = await executeFiller({ path: "pages.pdf" }, dir);
		assert.match(all.text, /## Physical page 101/);
		assert.equal(all.details.totalPages, 101);
		assert.equal(all.details.lastPage, 101);
		const selected = await executeFiller({ path: "pages.pdf", first_page: 100 }, dir);
		assert.doesNotMatch(selected.text, /## Physical page 99/);
		assert.match(selected.text, /## Physical page 101/);
		const empty = await executeFiller({ path: "pages.pdf", first_page: 102 }, dir);
		assert.match(empty.text, /No pages returned; requested first page 102 exceeds total pages 101/);
		assert.equal(empty.details.lastPage, null);
		const abort = new AbortController();
		abort.abort();
		await assert.rejects(executeFiller({ path: "pages.pdf" }, dir, abort.signal), /aborted/);
		await assert.rejects(executeFiller({ path: "pages.pdf", last_page: 100001 }, dir), /100000/);
	} finally {
		await rm(dir, { recursive: true, force: true });
	}
});

test("PDF viewing reports text truncation without losing page metadata", async () => {
	const dir = await mkdtemp(join(tmpdir(), "liteparse-long-"));
	try {
		const pdf = await PDFDocument.create();
		const font = await pdf.embedFont(StandardFonts.Helvetica);
		for (let i = 0; i < 40; i++) {
			const page = pdf.addPage();
			for (let line = 0; line < 40; line++) {
				page.drawText(`Line ${line} ${"synthetic content ".repeat(4)}`, {
					font,
					size: 8,
					x: 10,
					y: 800 - line * 18,
				});
			}
		}
		await writeFile(join(dir, "long.pdf"), await pdf.save());
		const result = await executeFiller({ path: "long.pdf" }, dir);
		assert.equal(result.details.totalPages, 40);
		assert.equal(result.details.lastPage, 40);
		assert.equal((result.details.truncation as { truncated: boolean }).truncated, true);
		assert.match(result.text, /PDF text truncated; selected pages 1–40 are not fully shown/);
		assert.equal(typeof result.details.continuationPage, "number");
		assert.match(result.text, new RegExp(`Reread from page ${result.details.continuationPage}`));
	} finally {
		await rm(dir, { recursive: true, force: true });
	}
});

test("missing LiteParse dependency exits without leaking diagnostics", async () => {
	const dir = await mkdtemp(join(tmpdir(), "liteparse-missing-"));
	try {
		const helper = join(dir, "helper.mjs");
		await copyFile(new URL("../src/liteparse-helper.mjs", import.meta.url), helper);
		assert.throws(
			() => execFileSync(process.execPath, [helper], { input: "{}" }),
			(error: unknown) => {
				assert.ok(error && typeof error === "object" && "status" in error && "stderr" in error);
				assert.equal(error.status, 2);
				assert.equal(String(error.stderr), "");
				return true;
			},
		);
	} finally {
		await rm(dir, { recursive: true, force: true });
	}
});

test("native dependency failure is actionable and suppresses diagnostics", async () => {
	if (process.platform === "win32") return;
	const dir = await mkdtemp(join(tmpdir(), "liteparse-node-"));
	const previous = process.env.PATH;
	try {
		const node = join(dir, "node");
		await writeFile(
			node,
			"#!/bin/sh\nIFS= read -r request\necho 'private /sensitive/path' >&2\nexit 2\n",
		);
		await chmod(node, 0o755);
		process.env.PATH = dir;
		await assert.rejects(extractLiteParse("/private/file.pdf", { firstPage: 1, lastPage: 1 }), {
			message:
				"LiteParse or its native addon is unavailable; reinstall optional dependencies for a supported platform",
		});
	} finally {
		process.env.PATH = previous;
		await rm(dir, { recursive: true, force: true });
	}
});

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
			/PDF input exceeds 32 MiB/,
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
