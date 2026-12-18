import assert from "node:assert/strict";
import { mkdir, mkdtemp, readdir, readFile, rm, truncate, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { degrees, PDFDocument, rgb } from "@cantoo/pdf-lib";
import { executeFiller } from "../src/index.js";

function dimensions(png: Buffer): number[] {
	assert.equal(png.subarray(0, 8).toString("hex"), "89504e470d0a1a0a");
	assert.equal(png.toString("ascii", 12, 16), "IHDR");
	assert.equal(png.subarray(-8, -4).toString("ascii"), "IEND");
	return [png.readUInt32BE(16), png.readUInt32BE(20)];
}

test("LiteParse images preserve physical numbering, PDF rotation and CropBox", async (t) => {
	const dir = await mkdtemp(join(tmpdir(), "pi-filler-pdf-image-"));
	t.after(() => rm(dir, { recursive: true, force: true }));
	const pdf = await PDFDocument.create();
	pdf.addPage([72, 144]);
	const cropped = pdf.addPage([144, 216]);
	cropped.setCropBox(36, 36, 72, 144);
	cropped.drawRectangle({ x: 0, y: 0, width: 30, height: 200, color: rgb(1, 0, 0) });
	const rotated = pdf.addPage([72, 144]);
	rotated.setRotation(degrees(90));
	rotated.drawRectangle({ x: 12, y: 12, width: 48, height: 100, color: rgb(0, 0, 1) });
	const plain = pdf.addPage([144, 72]);
	const field = pdf.getForm().createTextField("Synthetic");
	field.setText("Not part of the screenshot");
	field.addToPage(plain, { x: 10, y: 10, width: 100, height: 30 });
	pdf.addPage([144, 72]);
	for (let i = 5; i < 10; i++) pdf.addPage([72, 72]);
	const original = await pdf.save();
	await writeFile(join(dir, "synthetic.pdf"), original);
	const output = "render.[draft]";
	const request = { path: "synthetic.pdf", view: "image", output: `${output}.png` } as const;
	await writeFile(join(dir, `${output}.png`), "legacy unnumbered");
	await writeFile(join(dir, `${output}-09.png`), "legacy padded");
	await writeFile(join(dir, `${output}-notes.png`), "unrelated");
	const all = (await executeFiller(request, dir)).details.files as string[];
	assert.deepEqual(
		all,
		Array.from({ length: 10 }, (_, i) => join(dir, `${output}-${i + 1}.png`)),
	);
	const [blank, crop, turned, form, noForm] = await Promise.all(
		all.slice(0, 5).map((path) => readFile(path)),
	);
	assert.deepEqual(dimensions(crop), [96, 192]);
	assert.deepEqual(crop, blank, "content outside CropBox should be clipped");
	assert.deepEqual(dimensions(turned), [192, 96]);
	assert.deepEqual(form, noForm, "static screenshots should omit this AcroForm appearance");
	assert.notDeepEqual(turned, noForm, "rotation should retain drawn content");
	assert.equal(await readFile(join(dir, `${output}-notes.png`), "utf8"), "unrelated");
	for (const name of [`${output}.png`, `${output}-09.png`]) {
		await assert.rejects(readFile(join(dir, name)), { code: "ENOENT" });
	}

	const subset = await executeFiller({ ...request, first_page: 2, last_page: 3 }, dir);
	assert.deepEqual(subset.details.files, all.slice(1, 3));
	assert.deepEqual(await readFile(all[1]), crop);
	assert.deepEqual(await readFile(all[2]), turned);
	const trailing = await executeFiller({ ...request, first_page: 10, last_page: 999 }, dir);
	assert.deepEqual(trailing.details.files, [all[9]]);
	assert.deepEqual(await readdir(dir), [
		`${output}-10.png`,
		`${output}-notes.png`,
		"synthetic.pdf",
	]);
	assert.deepEqual(await readFile(join(dir, request.path)), Buffer.from(original));
});

test("PDF screenshot failures preserve prior output and clean staging files", async (t) => {
	const dir = await mkdtemp(join(tmpdir(), "pi-filler-image-fail-"));
	t.after(() => rm(dir, { recursive: true, force: true }));
	const request = { path: "synthetic.pdf", view: "image", output: "render" } as const;
	const source = join(dir, request.path);
	const prior = join(dir, "render-1.png");
	await writeFile(prior, "previous image");
	await writeFile(source, "invalid PDF");
	await assert.rejects(executeFiller(request, dir), { message: "PDF rendering failed" });
	await truncate(source, 32 * 1024 * 1024 + 1);
	await assert.rejects(executeFiller(request, dir), /PDF input exceeds 32 MiB/);
	const pdf = await PDFDocument.create();
	for (let i = 0; i < 21; i++) pdf.addPage([72, 72]);
	await writeFile(source, await pdf.save());
	await assert.rejects(executeFiller(request, dir), /exceed 20 pages/);
	await assert.rejects(executeFiller({ ...request, first_page: 22 }, dir), /past the end/);
	await assert.rejects(executeFiller({ ...request, last_page: 100_001 }, dir), /within 1–100000/);
	await mkdir(join(dir, "render-2.png"));
	await assert.rejects(
		executeFiller({ ...request, last_page: 2 }, dir),
		/output path is a directory/,
	);
	assert.equal(await readFile(prior, "utf8"), "previous image");
	assert.deepEqual(await readdir(dir), ["render-1.png", "render-2.png", "synthetic.pdf"]);
});
