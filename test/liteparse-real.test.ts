import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import {
	chmod,
	copyFile,
	mkdir,
	mkdtemp,
	readdir,
	readFile,
	rm,
	stat,
	truncate,
	writeFile,
} from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test, { type TestContext } from "node:test";
import { setTimeout as delay } from "node:timers/promises";
import { PDFDocument, StandardFonts } from "@cantoo/pdf-lib";
import { executeFiller } from "../src/index.js";
import { extractLiteParse, searchLiteParse } from "../src/liteparse.js";
import { renderPdfPages } from "../src/pdf.js";

function setTestEnv(t: TestContext, env: Record<string, string>) {
	for (const [key, value] of Object.entries(env)) {
		const previous = process.env[key];
		process.env[key] = value;
		t.after(() => {
			if (previous === undefined) delete process.env[key];
			else process.env[key] = previous;
		});
	}
}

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

test("missing OCR data fails before LiteParse import; neither error leaks diagnostics", async () => {
	const dir = await mkdtemp(join(tmpdir(), "liteparse-missing-"));
	try {
		const helper = join(dir, "helper.mjs");
		await copyFile(new URL("../src/liteparse-helper.mjs", import.meta.url), helper);
		for (const [input, status] of [
			["{}", 2],
			['{"ocr":true}', 6],
		] as const) {
			assert.throws(
				() =>
					execFileSync(process.execPath, [helper], {
						input,
						env: { ...process.env, TESSDATA_PREFIX: dir },
					}),
				(error: unknown) => {
					assert.ok(error && typeof error === "object" && "status" in error && "stderr" in error);
					assert.equal(error.status, status);
					assert.equal(String(error.stderr), "");
					return true;
				},
			);
		}
	} finally {
		await rm(dir, { recursive: true, force: true });
	}
});

test("OCR preflight retries unreadable or failed copies and distinguishes staging errors", async (t) => {
	const dir = await mkdtemp(join(tmpdir(), "liteparse-preflight-"));
	t.after(() => rm(dir, { recursive: true, force: true }));
	const helper = join(dir, "helper.mjs");
	const preload = join(dir, "preload.cjs");
	await copyFile(new URL("../src/liteparse-helper.mjs", import.meta.url), helper);
	await writeFile(
		preload,
		`const fs = require('node:fs');
const original = { ...fs.promises };
const first = '/usr/share/tessdata/eng.traineddata';
const second = '/usr/share/tesseract-ocr/5/tessdata/eng.traineddata';
for (const name of ['stat', 'open', 'copyFile']) {
  fs.promises[name] = async (...args) => {
    if (args[0] === first && ((name === 'open' && process.env.FAIL === 'open') ||
        (name === 'copyFile' && process.env.FAIL === 'copy'))) throw new Error('private');
    if (args[0] === first || args[0] === second) args[0] = process.env.MODEL;
    return original[name](...args);
  };
}
require('node:module').syncBuiltinESMExports();
`,
	);
	const model = join(dir, "model");
	await writeFile(model, "synthetic model");
	for (const failure of ["open", "copy"]) {
		const temporary = join(dir, failure);
		await mkdir(temporary);
		assert.throws(
			() =>
				execFileSync(process.execPath, [helper], {
					input: JSON.stringify({ ocr: true, temporary }),
					env: {
						...process.env,
						TESSDATA_PREFIX: "",
						NODE_OPTIONS: `--require=${preload}`,
						MODEL: model,
						FAIL: failure,
					},
				}),
			(error: unknown) => {
				assert.ok(error && typeof error === "object" && "status" in error && "stderr" in error);
				assert.equal(error.status, 2); // Staged successfully, then import failed.
				assert.equal(String(error.stderr), "");
				return true;
			},
		);
		assert.equal(
			await readFile(join(temporary, "tessdata", "eng.traineddata"), "utf8"),
			"synthetic model",
		);
	}
	const copyFailure = join(dir, "copy-failure");
	await mkdir(copyFailure);
	assert.throws(
		() =>
			execFileSync(process.execPath, [helper], {
				input: JSON.stringify({ ocr: true, temporary: copyFailure }),
				env: {
					...process.env,
					TESSDATA_PREFIX: "/usr/share/tessdata",
					NODE_OPTIONS: `--require=${preload}`,
					MODEL: model,
					FAIL: "copy",
				},
			}),
		(error: unknown) => {
			assert.ok(error && typeof error === "object" && "status" in error && "stderr" in error);
			assert.equal(error.status, 1);
			assert.equal(String(error.stderr), "");
			return true;
		},
	);
	assert.throws(
		() =>
			execFileSync(process.execPath, [helper], {
				input: JSON.stringify({ ocr: true, temporary: model }),
				env: {
					...process.env,
					TESSDATA_PREFIX: "",
					NODE_OPTIONS: `--require=${preload}`,
					MODEL: model,
				},
			}),
		(error: unknown) => {
			assert.ok(error && typeof error === "object" && "status" in error && "stderr" in error);
			assert.equal(error.status, 1);
			assert.equal(String(error.stderr), "");
			return true;
		},
	);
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

test("PDF OCR is opt-in and uses existing English data for raster read and search", async (t) => {
	const dir = await mkdtemp(join(tmpdir(), "liteparse-ocr-test-"));
	t.after(() => rm(dir, { recursive: true, force: true }));
	const source = await PDFDocument.create();
	const font = await source.embedFont(StandardFonts.Helvetica);
	const page = source.addPage([612, 300]);
	for (const [i, line] of [
		"Synthetic Orchard",
		"English scan test",
		"Black text on white",
	].entries()) {
		page.drawText(line, { font, size: 32, x: 72, y: 200 - i * 44 });
	}
	const seed = join(dir, "seed.pdf");
	await writeFile(seed, await source.save());
	const [raster] = await renderPdfPages(seed, join(dir, "raster"));
	const pdf = await PDFDocument.create();
	pdf.addPage();
	pdf.addPage([612, 300]).drawImage(await pdf.embedPng(await readFile(raster)), {
		x: 0,
		y: 0,
		width: 612,
		height: 300,
	});
	await writeFile(join(dir, "scan.pdf"), await pdf.save());

	const installed = process.env.TESSDATA_PREFIX;
	const home = join(dir, "home");
	const temp = join(dir, "tmp");
	const missing = join(dir, "missing");
	for (const path of [home, temp, missing]) await mkdir(path);
	setTestEnv(t, {
		HOME: home,
		USERPROFILE: home,
		XDG_CACHE_HOME: home,
		TMPDIR: temp,
		TMP: temp,
		TEMP: temp,
		TESSDATA_PREFIX: missing,
	});
	const read = { path: "scan.pdf", first_page: 2, last_page: 2 };
	const search = { ...read, query: "Synthetic Orchard", literal: true };
	assert.doesNotMatch((await executeFiller(read, dir)).text, /Orchard/);
	assert.equal((await executeFiller(search, dir)).details.matchCount, 0);
	assert.equal((await executeFiller({ ...search, ocr: false }, dir)).details.matchCount, 0);
	const missingData = /PDF OCR requires a readable, nonempty eng\.traineddata/;
	await assert.rejects(executeFiller({ ...read, ocr: true }, dir), missingData);
	const wrongData = join(missing, "eng.traineddata");
	await mkdir(wrongData);
	await assert.rejects(executeFiller({ ...search, ocr: true }, dir), missingData);
	await rm(wrongData, { recursive: true });
	await writeFile(wrongData, "not Tesseract data");
	await assert.rejects(
		executeFiller({ ...read, ocr: true }, dir),
		/PDF extraction with OCR failed/,
	);
	assert.deepEqual(await readdir(home), []);
	assert.deepEqual(await readdir(temp), []);

	const candidates = installed
		? [installed]
		: ["/usr/share/tessdata", "/usr/share/tesseract-ocr/5/tessdata"];
	for (const candidate of candidates) {
		if (!(await stat(join(candidate, "eng.traineddata")).catch(() => undefined))?.isFile())
			continue;
		process.env.TESSDATA_PREFIX = candidate;
		const extracted = await executeFiller({ ...read, ocr: true }, dir);
		assert.match(extracted.text, /## Physical page 2[\s\S]*Synthetic Orchard/);
		assert.equal(extracted.details.totalPages, 2);
		const found = await executeFiller({ ...search, ocr: true }, dir);
		assert.equal(found.details.matchCount, 1);
		assert.match(found.text, /^page 2: .*Synthetic Orchard/);
		assert.deepEqual(await readdir(home), []);
		assert.deepEqual(await readdir(temp), []);
		return;
	}
	t.skip("Install English Tesseract data or set TESSDATA_PREFIX for real OCR");
});

test("PDF OCR cancellation cleans the running helper's private home and cache", {
	skip: process.platform === "win32",
}, async (t) => {
	const dir = await mkdtemp(join(tmpdir(), "liteparse-ocr-cancel-"));
	t.after(() => rm(dir, { recursive: true, force: true }));
	const home = join(dir, "home");
	const temp = join(dir, "tmp");
	const ready = join(dir, "ready");
	await mkdir(home);
	await mkdir(temp);
	const node = join(dir, "node");
	await writeFile(
		node,
		`#!${process.execPath}
const fs = require('node:fs');
fs.writeFileSync(process.env.HOME + '/home-marker', 'test');
fs.writeFileSync(process.env.XDG_CACHE_HOME + '/cache-marker', 'test');
fs.writeFileSync(${JSON.stringify(ready)}, process.env.HOME);
setInterval(() => {}, 1000);
`,
		{ mode: 0o700 },
	);
	setTestEnv(t, { PATH: dir, HOME: home, XDG_CACHE_HOME: home, TMPDIR: temp });
	const controller = new AbortController();
	const cancelled = assert.rejects(
		executeFiller({ path: "scan.pdf", query: "test", ocr: true }, dir, controller.signal),
		/aborted/,
	);
	try {
		let childHome: string | undefined;
		for (let i = 0; i < 200; i++) {
			childHome = await readFile(ready, "utf8").catch(() => undefined);
			if (childHome) break;
			await delay(25);
		}
		assert.match(childHome ?? "", /pi-filler-ocr-/);
		assert.deepEqual((await readdir(childHome ?? home)).sort(), ["cache-marker", "home-marker"]);
	} finally {
		controller.abort();
		await cancelled;
	}
	assert.deepEqual(await readdir(home), []);
	assert.deepEqual(await readdir(temp), []);
});

test("OCR is rejected on PDF image, comment, and Office reads", async () => {
	await assert.rejects(
		executeFiller({ path: "scan.pdf", view: "image", output: "out", ocr: false }, "."),
		/does not accept ocr/,
	);
	await assert.rejects(
		executeFiller({ path: "scan.pdf", view: "comments", ocr: true }, "."),
		/does not accept ocr/,
	);
	await assert.rejects(
		executeFiller(
			{ path: "file.docx", format: "docx", action: "read", view: "text", ocr: true },
			".",
		),
		/does not accept ocr/,
	);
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
