import assert from "node:assert/strict";
import {
	access,
	chmod,
	mkdir,
	mkdtemp,
	readdir,
	readFile,
	rm,
	symlink,
	writeFile,
} from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import test, { type TestContext } from "node:test";
import { setTimeout as delay } from "node:timers/promises";
import { PDFDocument } from "@cantoo/pdf-lib";
import { executeFiller } from "../src/index.js";

async function fixture(t: TestContext, mode = "success") {
	const directory = await mkdtemp(join(tmpdir(), "pi-filler-profile-test-"));
	const scratch = join(directory, "scratch with spaces");
	await mkdir(scratch);
	const log = join(directory, "profiles.jsonl");
	const pdfPath = join(directory, "synthetic.pdf");
	const pdf = await PDFDocument.create();
	pdf.addPage([72, 144]);
	pdf.addPage([144, 72]);
	await writeFile(pdfPath, await pdf.save());
	const changes = {
		PATH: `${directory}:${process.env.PATH ?? ""}`,
		TMPDIR: scratch,
		OFFICE_PROFILE_LOG: log,
		OFFICE_TEST_MODE: mode,
		OFFICE_PDF: pdfPath,
	};
	const previous = Object.fromEntries(Object.keys(changes).map((key) => [key, process.env[key]]));
	t.after(async () => {
		for (const [key, value] of Object.entries(previous)) {
			if (value === undefined) delete process.env[key];
			else process.env[key] = value;
		}
		await rm(directory, { recursive: true, force: true });
	});
	const executable = join(directory, "libreoffice");
	await writeFile(
		executable,
		`#!/usr/bin/env node

const fs = require('node:fs');
const path = require('node:path');
const {fileURLToPath} = require('node:url');
const args = process.argv.slice(2);
const flag = args.find(a => a.startsWith('-env:UserInstallation='));
if (!flag) throw Error('missing isolated profile');
const uri = flag.slice('-env:UserInstallation='.length);
const profile = fileURLToPath(uri);
const out = args[args.indexOf('--outdir') + 1];
if (path.dirname(profile) !== out || path.basename(profile) !== 'profile') throw Error('profile not private');
fs.mkdirSync(profile);
fs.appendFileSync(process.env.OFFICE_PROFILE_LOG, JSON.stringify({uri,profile,out})+'\\n');
if (process.env.OFFICE_TEST_MODE === 'converter-fail') {
	fs.writeSync(2, 'converter fixture failure: synthetic cell value\\n');
	process.exit(44);
}
const input = args.at(-1);
if (!fs.existsSync(input)) throw Error('missing source');
const target = path.join(out, path.basename(input, path.extname(input))+'.pdf');
if (process.env.OFFICE_TEST_MODE === 'render-fail') fs.writeFileSync(target, 'invalid synthetic PDF');
else fs.copyFileSync(process.env.OFFICE_PDF, target);
`,
	);
	await chmod(executable, 0o755);
	Object.assign(process.env, changes);
	return { directory, scratch, log };
}

function input(format: "docx" | "pptx" | "xlsx", directory: string) {
	return {
		format,
		action: "read" as const,
		view: "image" as const,
		path: join(directory, `input.${format}`),
		output: join(directory, `${format}-render`),
	};
}

test("concurrent office renders have unique encoded profiles and clean all temporary data", async (t) => {
	const { directory, scratch, log } = await fixture(t);
	const formats = ["docx", "pptx", "xlsx"] as const;
	for (const format of formats) await writeFile(input(format, directory).path, "source");
	await Promise.all(
		formats.map(async (format) => {
			const result = await executeFiller(
				{ ...input(format, directory), first_page: 2, last_page: 2 },
				directory,
			);
			const image = join(directory, `${format}-render-2.png`);
			assert.deepEqual(result, {
				text: `Rendered 1 PDF page image:\n${image}`,
				details: { files: [image] },
			});
			const bytes = await readFile(image);
			assert.equal(bytes.subarray(0, 8).toString("hex"), "89504e470d0a1a0a");
			assert.equal(bytes.readUInt32BE(16), 192);
			assert.equal(bytes.readUInt32BE(20), 96);
			assert.equal(await readFile(input(format, directory).path, "utf8"), "source");
		}),
	);
	const records = (await readFile(log, "utf8"))
		.trim()
		.split("\n")
		.map((line) => JSON.parse(line));
	assert.equal(records.length, 3);
	assert.equal(new Set(records.map((record) => record.profile)).size, 3);
	for (const record of records) {
		assert.match(record.uri, /^file:\/\//);
		assert.match(record.uri, /%20/);
		await assert.rejects(access(record.profile), { code: "ENOENT" });
		await assert.rejects(access(dirname(record.profile)), { code: "ENOENT" });
	}
	assert.deepEqual(await readdir(scratch), []);
});

test("Office image publication checks the original input, not just the temporary PDF", async (t) => {
	const { directory, scratch } = await fixture(t);
	const request = input("pptx", directory);
	const target = `${request.output}-1.png`;
	await writeFile(target, "source");
	await symlink(target, request.path);
	await assert.rejects(executeFiller({ ...request, last_page: 1 }, directory), /aliases an input/);
	assert.equal(await readFile(request.path, "utf8"), "source");
	assert.equal(await readFile(target, "utf8"), "source");
	assert.deepEqual(await readdir(scratch), []);
});

for (const mode of ["converter-fail", "render-fail"] as const) {
	test(`${mode} cleans profiles and preserves the actual target's prior render`, async (t) => {
		const { directory, scratch, log } = await fixture(t, mode);
		const request = input("docx", directory);
		await writeFile(request.path, "unchanged source");
		const image = `${request.output}-1.png`;
		await writeFile(image, "previous image");
		await assert.rejects(
			executeFiller(request, directory),
			mode === "converter-fail" ? /fixture failure/ : /PDF rendering failed/,
		);
		assert.equal(await readFile(image, "utf8"), "previous image");
		assert.equal(await readFile(request.path, "utf8"), "unchanged source");
		const record = JSON.parse((await readFile(log, "utf8")).trim());
		await assert.rejects(access(record.profile), { code: "ENOENT" });
		await assert.rejects(access(record.out), { code: "ENOENT" });
		assert.deepEqual(await readdir(scratch), []);
	});
}

for (const [mode, message] of [
	["converter-fail", "libreoffice exited with code 44"],
	["render-fail", "PDF rendering failed"],
]) {
	test(`XLSX ${mode} hides diagnostics and preserves prior output`, async (t) => {
		const { directory, scratch } = await fixture(t, mode);
		const request = input("xlsx", directory);
		await writeFile(request.path, "source");
		const image = `${request.output}-1.png`;
		await writeFile(image, "previous image");
		await assert.rejects(executeFiller(request, directory), { message });
		assert.equal(await readFile(image, "utf8"), "previous image");
		assert.deepEqual(await readdir(scratch), []);
	});
}

test("cancelling after a native screenshot is staged preserves prior output and cleans both stages", async (t) => {
	const { directory, scratch } = await fixture(t);
	const preload = join(directory, "pause.cjs");
	const ready = join(directory, "ready");
	await writeFile(
		preload,
		`const fs = require('node:fs');
const write = fs.promises.writeFile;
fs.promises.writeFile = async (path, ...args) => {
  await write(path, ...args);
  if (typeof path === 'string' && path.includes('.pi-filler-images-') && path.endsWith('.png')) {
    fs.writeFileSync(${JSON.stringify(ready)}, path);
    await new Promise(() => setInterval(() => {}, 1000));
  }
};
require('node:module').syncBuiltinESMExports();
`,
	);
	const previous = process.env.NODE_OPTIONS;
	process.env.NODE_OPTIONS = `${previous ?? ""} --require=${preload}`;
	t.after(() => {
		if (previous === undefined) delete process.env.NODE_OPTIONS;
		else process.env.NODE_OPTIONS = previous;
	});
	const request = input("docx", directory);
	await writeFile(request.path, "source");
	await writeFile(`${request.output}-1.png`, "prior image");
	const controller = new AbortController();
	const rendering = assert.rejects(
		executeFiller(request, directory, controller.signal),
		/Operation aborted/,
	);
	try {
		let staged: string | undefined;
		for (let i = 0; i < 250 && !staged; i++) {
			staged = await readFile(ready, "utf8").catch(() => undefined);
			if (!staged) await delay(20);
		}
		assert.ok(staged, "screenshot was not staged");
		await access(staged);
	} finally {
		controller.abort();
		await rendering;
	}
	assert.equal(await readFile(`${request.output}-1.png`, "utf8"), "prior image");
	assert.ok((await readdir(directory)).every((name) => !name.startsWith(".pi-filler-images-")));
	assert.deepEqual(await readdir(scratch), []);
});

test("pre-aborted rendering preserves input/output and removes the private directory", async (t) => {
	const { directory, scratch } = await fixture(t);
	const request = input("xlsx", directory);
	await writeFile(request.path, "source");
	await writeFile(`${request.output}-1.png`, "old image");
	const controller = new AbortController();
	controller.abort();
	await assert.rejects(executeFiller(request, directory, controller.signal), /aborted/);
	assert.equal(await readFile(`${request.output}-1.png`, "utf8"), "old image");
	assert.equal(await readFile(request.path, "utf8"), "source");
	assert.deepEqual(await readdir(scratch), []);
});
