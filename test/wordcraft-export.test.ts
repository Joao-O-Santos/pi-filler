import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { chmod, mkdtemp, readdir, readFile, rename, rm, stat, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import test from "node:test";
import { PDFDocument } from "@cantoo/pdf-lib";
import { executeFiller } from "../src/index.js";
import { exportOfficePdf } from "../src/office-export.js";
import { writeDocx } from "../src/pandoc.js";
import { readPdfText } from "../src/pdf.js";

async function directory(t: test.TestContext) {
	const dir = await mkdtemp(join(tmpdir(), "pi-filler-wordcraft-test-"));
	t.after(() => rm(dir, { recursive: true, force: true }));
	return dir;
}

async function fake(t: test.TestContext) {
	const dir = await directory(t);
	const input = join(dir, "synthetic private name.DOCX");
	const output = join(dir, "synthetic output name.pdf");
	const pdfPath = join(dir, "fixture.pdf");
	const calls = join(dir, "calls.jsonl");
	const fallback = join(dir, "fallback");
	await writeFile(input, "synthetic private content");
	await writeFile(output, "prior output");
	const pdf = await PDFDocument.create();
	pdf.addPage();
	await writeFile(pdfPath, await pdf.save());
	const executable = join(dir, "wordcraft-cli");
	await writeFile(
		executable,
		`#!${process.execPath}
const fs = require('node:fs');
const args = process.argv.slice(2);
const mode = process.env.TEST_MODE;
const cwd = process.cwd();
fs.appendFileSync(${JSON.stringify(calls)}, JSON.stringify({args, cwd, files: fs.readdirSync(cwd)}) + '\\n');
if (process.env.WORDCRAFT_PASSWORD) process.exit(1);
if (args[0] === '--version') {
  console.log(mode === 'badVersion' ? 'synthetic private diagnostics' : 'wordcraft-cli 0.21.0');
  process.exit(0);
}
if (args[1] === '--help') {
  console.log(mode === 'noStrict' ? 'wordcraft-cli convert <in> <out> [--markup]' : 'wordcraft-cli convert <in> <out> [--markup] [--strict]');
  process.exit(0);
}
if (fs.readFileSync(args[1], 'utf8') !== 'synthetic private content') process.exit(1);
if (mode === 'timeout') setInterval(() => {}, 1000);
else if (mode === 'buffer') process.stderr.write('synthetic private diagnostics'.repeat(5000));
else if (mode === 'symlink') fs.symlinkSync(${JSON.stringify(pdfPath)}, args[2]);
else if (mode === 'oversized') fs.closeSync(fs.openSync(args[2], 'w')), fs.truncateSync(args[2], 129 * 1024 * 1024);
else if (mode === 'badPdf') fs.writeFileSync(args[2], 'synthetic private diagnostics');
else if (mode !== 'missingPdf') fs.copyFileSync(${JSON.stringify(pdfPath)}, args[2]);
if (mode === 'strict') {
  console.error('synthetic private diagnostics');
  process.exit(3);
}
if (mode === 'failure') {
  console.log('synthetic private diagnostics');
  process.exit(1);
}
`,
	);
	const libreoffice = join(dir, "libreoffice");
	await writeFile(
		libreoffice,
		`#!${process.execPath}\nrequire('node:fs').writeFileSync(${JSON.stringify(fallback)}, 'unexpected fallback');\n`,
	);
	await chmod(executable, 0o755);
	await chmod(libreoffice, 0o755);
	return { dir, input, output, calls, fallback };
}

async function logged(path: string) {
	return (await readFile(path, "utf8"))
		.trim()
		.split("\n")
		.map(
			(line) =>
				JSON.parse(line) as {
					args: string[];
					cwd: string;
					files: string[];
				},
		);
}

test("explicit WordCraft routes both review modes, probes before staging and returns only evidence", async (t) => {
	const { dir, input, output, calls, fallback } = await fake(t);
	const previous = process.env.PATH;
	const previousPassword = process.env.WORDCRAFT_PASSWORD;
	process.env.PATH = dir;
	process.env.WORDCRAFT_PASSWORD = "synthetic unused password";
	t.after(() => {
		if (previous === undefined) delete process.env.PATH;
		else process.env.PATH = previous;
		if (previousPassword === undefined) delete process.env.WORDCRAFT_PASSWORD;
		else process.env.WORDCRAFT_PASSWORD = previousPassword;
	});
	for (const review of ["clean", "markup"] as const) {
		const result = await executeFiller(
			{
				format: "pdf",
				action: "export",
				path: input,
				output,
				export_backend: "wordcraft",
				wordcraft_review: review,
			},
			dir,
		);
		assert.equal(result.details.pageCount, 1);
		assert.equal(result.details.wordcraftReview, review);
		assert.deepEqual(result.details.backend, {
			name: "WordCraft",
			version: "wordcraft-cli 0.21.0",
		});
		assert.doesNotMatch(result.text, /synthetic private|source\.docx/);
	}
	const entries = await logged(calls);
	assert.equal(entries.length, 6);
	for (const [offset, markup] of [
		[0, false],
		[3, true],
	] as const) {
		const [version, help, conversion] = entries.slice(offset, offset + 3);
		assert.deepEqual(version.args, ["--version"]);
		assert.deepEqual(help.args, ["convert", "--help"]);
		assert.deepEqual(version.files, []);
		assert.deepEqual(help.files, []);
		assert.deepEqual(conversion.files, ["source.docx"]);
		assert.deepEqual(conversion.args, [
			"convert",
			join(conversion.cwd, "source.docx"),
			join(conversion.cwd, "source.pdf"),
			"--strict",
			...(markup ? ["--markup"] : []),
		]);
		assert.notEqual(conversion.cwd, dirname(input));
		await assert.rejects(stat(conversion.cwd), /ENOENT/);
	}
	assert.notEqual(entries[2].cwd, entries[5].cwd);
	assert.equal(await readFile(input, "utf8"), "synthetic private content");
	assert.equal((await PDFDocument.load(await readFile(output))).getPageCount(), 1);
	assert.equal((await stat(output)).mode & 0o077, 0);
	await assert.rejects(stat(fallback), /ENOENT/);
});

test("WordCraft failures are private, never fall back, and preserve the source and old PDF", async (t) => {
	const { dir, input, output, calls, fallback } = await fake(t);
	const options = { backend: "wordcraft", wordcraftReview: "clean" } as const;
	for (const [mode, reason] of [
		["badVersion", /version probe/],
		["noStrict", /capability probe/],
		["strict", /strict PDF export refused/],
		["failure", /failed \(exit 1\)/],
		["missingPdf", /valid nonempty PDF/],
		["badPdf", /valid nonempty PDF/],
		["symlink", /valid nonempty PDF/],
		["oversized", /128 MiB/],
		["buffer", /diagnostic limit/],
		["timeout", /timed out/],
	] as const) {
		await assert.rejects(
			exportOfficePdf(input, output, {
				...options,
				env: { PATH: dir, TEST_MODE: mode },
				timeoutMs: mode === "timeout" ? 2000 : 5000,
			}),
			(error: Error) => {
				assert.match(error.message, reason);
				assert.doesNotMatch(error.message, /synthetic private|source\.docx/);
				return true;
			},
		);
		assert.equal(await readFile(output, "utf8"), "prior output");
	}
	await rename(join(dir, "wordcraft-cli"), join(dir, "unused-cli"));
	await assert.rejects(
		exportOfficePdf(input, output, { ...options, env: { PATH: dir } }),
		/wordcraft-cli.*not found/,
	);
	const entries = await logged(calls);
	assert.equal(
		entries.filter((entry) => entry.args[0] === "convert" && entry.args[1] !== "--help").length,
		8,
	);
	for (const cwd of new Set(entries.map((entry) => entry.cwd)))
		await assert.rejects(stat(cwd), /ENOENT/);
	assert.equal(await readFile(input, "utf8"), "synthetic private content");
	await assert.rejects(stat(fallback), /ENOENT/);
	assert.ok(!(await readdir(dir)).some((name) => name.startsWith(".pi-filler")));
});

test("real WordCraft strict DOCX export honors review visibility on synthetic markup", async (t) => {
	for (const executable of ["wordcraft-cli", "pandoc", "pdftotext"]) {
		const probe = spawnSync(executable, [executable === "pdftotext" ? "-v" : "--version"], {
			timeout: 5000,
		});
		if (probe.error && "code" in probe.error && probe.error.code === "ENOENT") {
			t.skip(`${executable} unavailable`);
			return;
		}
		assert.equal(probe.status, 0);
	}
	const dir = await directory(t);
	const md = join(dir, "example.md");
	const path = join(dir, "example.docx");
	await writeFile(
		md,
		'Sample paragraph [Inserted]{.insertion author="Test"} [Deleted]{.deletion author="Test"}. [Review note]{.comment-start id="1" author="Test"}Anchor[]{.comment-end id="1"}\n',
	);
	await writeDocx(md, path);
	const before = await readFile(path);
	for (const review of ["clean", "markup"] as const) {
		const output = join(dir, `${review}.pdf`);
		const result = await executeFiller(
			{
				format: "pdf",
				action: "export",
				path,
				output,
				export_backend: "wordcraft",
				wordcraft_review: review,
			},
			dir,
		);
		assert.equal(result.details.pageCount, 1);
		const { text } = await readPdfText(output);
		assert.match(text, /Sample paragraph/);
		assert.match(text, /Inserted/);
		if (review === "markup") {
			assert.match(text, /Deleted/);
			assert.match(text, /Review note/);
		} else assert.doesNotMatch(text, /Deleted|Review note/);
	}
	assert.deepEqual(await readFile(path), before);
});
