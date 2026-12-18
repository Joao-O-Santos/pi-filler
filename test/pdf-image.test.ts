import assert from "node:assert/strict";
import fs, {
	link,
	mkdir,
	mkdtemp,
	readdir,
	readFile,
	rm,
	symlink,
	truncate,
	writeFile,
} from "node:fs/promises";
import { syncBuiltinESMExports } from "node:module";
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
	assert.equal(await readFile(join(dir, `${output}.png`), "utf8"), "legacy unnumbered");
	await assert.rejects(readFile(join(dir, `${output}-09.png`)), { code: "ENOENT" });

	const subset = await executeFiller({ ...request, first_page: 2, last_page: 3 }, dir);
	assert.deepEqual(subset.details.files, all.slice(1, 3));
	assert.deepEqual(await readFile(all[1]), crop);
	assert.deepEqual(await readFile(all[2]), turned);
	const trailing = await executeFiller({ ...request, first_page: 10, last_page: 999 }, dir);
	assert.deepEqual(trailing.details.files, [all[9]]);
	assert.deepEqual(await readdir(dir), [
		`${output}-10.png`,
		`${output}-notes.png`,
		`${output}.png`,
		"synthetic.pdf",
	]);
	assert.deepEqual(await readFile(join(dir, request.path)), Buffer.from(original));
});

async function imageFixture(t: test.TestContext) {
	const dir = await mkdtemp(join(tmpdir(), "pi-filler-image-publication-"));
	t.after(() => rm(dir, { recursive: true, force: true }));
	const pdf = await PDFDocument.create();
	pdf.addPage([72, 72]);
	pdf.addPage([72, 72]);
	return { dir, bytes: Buffer.from(await pdf.save()) };
}

for (const alias of ["direct", "source symlink", "hard link", "output symlink"] as const) {
	test(`image publication preserves input on collision (${alias})`, async (t) => {
		const { dir, bytes } = await imageFixture(t);
		const collision = join(dir, "render-2.png");
		const source = alias === "direct" ? collision : join(dir, "source.pdf");
		if (alias === "source symlink") {
			await writeFile(collision, bytes);
			await symlink(collision, source);
		} else {
			await writeFile(source, bytes);
			if (alias === "hard link") await link(source, collision);
			if (alias === "output symlink") await symlink(source, collision);
		}
		const prior = join(dir, "render-1.png");
		await writeFile(prior, "previous image");
		const request = {
			format: "pdf",
			action: "read",
			view: "image",
			path: source,
			output: "render",
		} as const;
		for (const last_page of [1, 2]) {
			// Page 2 would be deleted in the first call and replaced in the second.
			await assert.rejects(executeFiller({ ...request, last_page }, dir), /input/);
			assert.deepEqual(await readFile(source), bytes);
			assert.deepEqual(await readFile(collision), bytes);
			assert.equal(await readFile(prior, "utf8"), "previous image");
		}
	});
}

test("dot prefixes stay in their output directory", async (t) => {
	const { dir, bytes } = await imageFixture(t);
	await writeFile(join(dir, "source.pdf"), bytes);
	for (const prefix of ["..", "."]) {
		const result = await executeFiller(
			{ path: "source.pdf", view: "image", output: `images/${prefix}.png`, last_page: 1 },
			dir,
		);
		assert.deepEqual(result.details.files, [join(dir, "images", `${prefix}-1.png`)]);
	}
	assert.deepEqual(await readdir(dir), ["images", "source.pdf"]);
});

test("a fresh numbered-looking prefix does not remove another family's image", async (t) => {
	const { dir, bytes } = await imageFixture(t);
	await writeFile(join(dir, "source.pdf"), bytes);
	const request = { path: "source.pdf", view: "image" } as const;
	await executeFiller({ ...request, output: "report", first_page: 2 }, dir);
	const image = join(dir, "report-2.png");
	const previous = await readFile(image);
	await executeFiller({ ...request, output: "report-2.png", last_page: 1 }, dir);
	assert.deepEqual(await readFile(image), previous);
	assert.deepEqual(await readdir(dir), ["report-2-1.png", "report-2.png", "source.pdf"]);
});

test("equivalent image destinations use the same publication queue", async (t) => {
	const { dir, bytes } = await imageFixture(t);
	await writeFile(join(dir, "report.pdf"), bytes);
	await mkdir(join(dir, "images"));
	await symlink(join(dir, "images"), join(dir, "alias"), "dir");
	// Observe the keys resolved by Pi's queue without relying on child process timing.
	const queuePaths = t.mock.method(fs, "realpath");
	syncBuiltinESMExports();
	t.after(() => {
		queuePaths.mock.restore();
		syncBuiltinESMExports();
	});
	await Promise.all(
		["images/", "images/report", "alias/report.PNG"].map((output, i) =>
			executeFiller(
				{
					path: "report.pdf",
					view: "image",
					output,
					first_page: i === 1 ? 2 : 1,
					last_page: i === 1 ? 2 : 1,
				},
				dir,
			),
		),
	);
	assert.equal(queuePaths.mock.callCount(), 3);
	const keys = await Promise.all(queuePaths.mock.calls.map(({ result }) => result));
	assert.equal(new Set(keys).size, 1);
	assert.equal((await readdir(join(dir, "images"))).length, 1);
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
