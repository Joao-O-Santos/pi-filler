import assert from "node:assert/strict";
import { mkdtemp, readdir, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { pathToFileURL } from "node:url";
import { executeFiller } from "../src/index.js";
import { MissingExecutableError, runCommand } from "../src/process.js";

for (const format of ["docx", "pptx", "xlsx"] as const) {
	test(`renders real synthetic ${format.toUpperCase()} through LibreOffice and LiteParse`, async (t) => {
		const dir = await mkdtemp(join(tmpdir(), "pi-filler-office-image-"));
		t.after(() => rm(dir, { recursive: true, force: true }));
		const path = `source.${format}`;
		try {
			if (format === "xlsx") {
				await writeFile(join(dir, "source.csv"), "Synthetic,Workbook\nData,123\n");
				const result = await runCommand(
					"libreoffice",
					[
						`-env:UserInstallation=${pathToFileURL(join(dir, "fixture-profile")).href}`,
						"--headless",
						"--convert-to",
						"xlsx",
						"source.csv",
					],
					{ cwd: dir },
				);
				assert.equal(result.code, 0);
			} else {
				await writeFile(
					join(dir, "source.md"),
					"# Synthetic first\n\nExample text\n\n# Synthetic second\n\nMore text\n",
				);
				const result = await runCommand("pandoc", ["source.md", "-o", path], { cwd: dir });
				assert.equal(result.code, 0);
			}
			const input = await readFile(join(dir, path));
			const page = format === "pptx" ? 2 : 1;
			const result = await executeFiller(
				{
					format,
					action: "read",
					view: "image",
					path,
					output: "images/",
					first_page: page,
					last_page: page,
				},
				dir,
			);
			const name = `source-${page}.png`;
			const image = join(dir, "images", name);
			assert.deepEqual(result.details.files, [image]);
			assert.deepEqual(await readdir(join(dir, "images")), [name]);
			const bytes = await readFile(image);
			assert.equal(bytes.subarray(0, 8).toString("hex"), "89504e470d0a1a0a");
			assert.ok(bytes.readUInt32BE(16) > 400 && bytes.readUInt32BE(20) > 400);
			assert.deepEqual(await readFile(join(dir, path)), input);
		} catch (error) {
			if (!(error instanceof MissingExecutableError)) throw error;
			t.skip(error.message);
		}
	});

	test(`${format.toUpperCase()} image reads require an output path`, async () => {
		await assert.rejects(
			executeFiller({ format, action: "read", view: "image", path: `input.${format}` }, tmpdir()),
			/image reads require output/,
		);
	});
}
