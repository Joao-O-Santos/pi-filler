import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import fs, {
	chmod,
	mkdir,
	mkdtemp,
	readdir,
	readFile,
	rm,
	stat,
	symlink,
	writeFile,
} from "node:fs/promises";
import { syncBuiltinESMExports } from "node:module";
import { tmpdir } from "node:os";
import { basename, dirname, join } from "node:path";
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
  if (mode === 'disappears') fs.unlinkSync(process.argv[1]);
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
if (mode === 'retarget') {
  fs.symlinkSync(process.env.TEST_NEW_TARGET, process.env.TEST_LINK + '.next', 'dir');
  fs.renameSync(process.env.TEST_LINK + '.next', process.env.TEST_LINK);
}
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

test("default DOCX export only falls back if WordCraft is absent and review is unspecified", async (t) => {
	const { dir, input, output, calls, fallback } = await fake(t);
	const executable = join(dir, "wordcraft-cli");
	const env = { PATH: dir };
	await assert.rejects(exportOfficePdf(input, output, { env }), /requires wordcraft_review/);
	assert.deepEqual(
		(await logged(calls)).map(({ args }) => args),
		[["--version"]],
	);
	assert.equal(await readFile(output, "utf8"), "prior output");

	await writeFile(executable, "#!/nonexistent/synthetic-interpreter\n");
	await assert.rejects(exportOfficePdf(input, output, { env }), /WordCraft version probe failed/);
	await chmod(executable, 0o644);
	await assert.rejects(exportOfficePdf(input, output, { env }), /WordCraft version probe failed/);
	await rm(executable);
	for (const wordcraftReview of ["clean", "markup"] as const) {
		await assert.rejects(
			exportOfficePdf(input, output, { env, wordcraftReview }),
			/LibreOffice cannot guarantee the requested wordcraft_review/,
		);
		assert.equal(await readFile(output, "utf8"), "prior output");
	}
	await assert.rejects(stat(fallback), /ENOENT/);

	await writeFile(
		join(dir, "libreoffice"),
		`#!${process.execPath}
const fs = require('node:fs');
if (process.argv[2] === '--version') console.log('LibreOffice test-backend');
else fs.copyFileSync(${JSON.stringify(join(dir, "fixture.pdf"))}, 'source.pdf');
`,
	);
	const result = await exportOfficePdf(input, output, { env });
	assert.deepEqual(result.backend, { name: "LibreOffice", version: "LibreOffice test-backend" });
	assert.ok(!("wordcraftReview" in result));
	assert.doesNotMatch(result.warnings.join("\n"), /fallback|WordCraft/i);
	assert.equal(result.pageCount, 1);

	// Explicit LibreOffice bypasses even a broken wordcraft-cli.
	await writeFile(executable, "#!/nonexistent/synthetic-interpreter\n", { mode: 0o755 });
	const explicit = await exportOfficePdf(input, output, { env, backend: "libreoffice" });
	assert.deepEqual(explicit.backend, result.backend);
});

test("WordCraft failures are private, never fall back, and preserve the source and old PDF", async (t) => {
	const { dir, input, output, calls, fallback } = await fake(t);
	const options = { wordcraftReview: "clean" } as const;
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
	await assert.rejects(
		exportOfficePdf(input, output, { ...options, env: { PATH: dir, TEST_MODE: "disappears" } }),
		/wordcraft-cli.*not found/,
	);
	await assert.rejects(
		exportOfficePdf(input, output, { ...options, backend: "wordcraft", env: { PATH: dir } }),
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

test("PDF export reports cleanup failure without hiding the outcome or leaking diagnostics", async (t) => {
	const { dir, input, output } = await fake(t);
	const remove = rm;
	const leaked: string[] = [];
	const rejectCleanup: typeof rm = async (path, options) => {
		const file = String(path);
		if (/^(pi-filler-export-|\.pi-filler-)/.test(basename(file))) {
			leaked.push(file);
			throw new Error(`synthetic private diagnostics: ${file}`);
		}
		return remove(path, options);
	};
	const mock = t.mock.method(fs, "rm", rejectCleanup);
	syncBuiltinESMExports();
	t.after(async () => {
		mock.mock.restore();
		syncBuiltinESMExports();
		for (const path of leaked) await remove(path, { recursive: true, force: true });
	});
	const options = { backend: "wordcraft", wordcraftReview: "clean", env: { PATH: dir } } as const;
	await assert.rejects(
		exportOfficePdf(input, output, { ...options, env: { PATH: dir, TEST_MODE: "failure" } }),
		(error: Error) => {
			assert.match(error.message, /WordCraft PDF conversion failed \(exit 1\)/);
			assert.match(error.message, /cleanup failed.*private files may remain/i);
			assert.doesNotMatch(error.message, /synthetic private|pi-filler-export-/);
			return true;
		},
	);
	assert.equal(await readFile(output, "utf8"), "prior output");
	assert.equal(leaked.length, 1);
	assert.ok((await readdir(leaked[0])).includes("source.docx"));

	const blocked = join(dir, "blocked.pdf");
	await mkdir(blocked);
	await assert.rejects(exportOfficePdf(input, blocked, options), {
		message: /Could not publish PDF export output.*cleanup failed/,
	});
	assert.equal(leaked.length, 3);
	const publicationDir = leaked.find((path) => basename(path).startsWith(".pi-filler-"));
	assert.ok(publicationDir);
	assert.deepEqual(await readdir(publicationDir), ["export.pdf"]);

	const result = await exportOfficePdf(input, output, options);
	assert.ok(result.warnings.some((warning) => /published.*cleanup failed/.test(warning)));
	assert.equal(leaked.length, 5);
	assert.equal((await PDFDocument.load(await readFile(output))).getPageCount(), 1);
});

test("PDF export refuses a destination symlink retargeted while the renderer runs", async (t) => {
	const { dir, input } = await fake(t);
	const original = join(dir, "original");
	const alternate = join(dir, "alternate");
	const link = join(dir, "destination");
	await mkdir(original);
	await mkdir(alternate);
	await symlink(original, link, "dir");
	const output = join(link, "nested", "export.pdf");
	const options = { backend: "wordcraft", wordcraftReview: "clean" } as const;
	await assert.rejects(
		exportOfficePdf(input, output, {
			...options,
			env: { PATH: dir, TEST_MODE: "retarget", TEST_LINK: link, TEST_NEW_TARGET: alternate },
		}),
		/output directory changed/i,
	);
	assert.deepEqual(await readdir(alternate), []);
	assert.deepEqual(await readdir(original), []);
	assert.equal(await readFile(input, "utf8"), "synthetic private content");

	const result = await exportOfficePdf(input, output, { ...options, env: { PATH: dir } });
	assert.equal(result.output, output);
	assert.equal((await PDFDocument.load(await readFile(output))).getPageCount(), 1);
});

test("real WordCraft strict DOCX export honors review visibility on synthetic markup", async (t) => {
	for (const executable of ["wordcraft-cli", "pandoc", "pdftotext"]) {
		const probe = spawnSync(executable, [executable === "pdftotext" ? "-v" : "--version"], {
			timeout: 5000,
		});
		if (probe.error && "code" in probe.error && probe.error.code === "ENOENT") {
			if (process.env.PI_FILLER_REQUIRE_WORDCRAFT === "1") throw probe.error;
			t.skip(`${executable} unavailable`);
			return;
		}
		assert.ifError(probe.error);
		assert.equal(probe.status, 0, `${executable} probe failed`);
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
				...(review === "markup" ? { export_backend: "wordcraft" } : {}),
				wordcraft_review: review,
			},
			dir,
		);
		assert.equal(result.details.pageCount, 1);
		assert.equal(result.details.wordcraftReview, review);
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
