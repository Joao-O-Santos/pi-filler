import assert from "node:assert/strict";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { executeFiller } from "../src/index.js";
import { extractLiteParse } from "../src/liteparse.js";
import { runCommand } from "../src/process.js";

test("real PPTX PDF export uses LibreOffice and omits the hidden slide", async (t) => {
	const dir = await mkdtemp(join(tmpdir(), "pi-filler-pptx-export-"));
	t.after(() => rm(dir, { recursive: true, force: true }));
	await writeFile(
		join(dir, "source.md"),
		"# Hidden synthetic slide\n\nHidden content\n\n# Visible synthetic slide\n\nVisible content\n",
	);
	const generated = await runCommand("pandoc", ["source.md", "-o", "source.pptx"], { cwd: dir });
	assert.equal(generated.code, 0);
	const source = join(dir, "source.pptx");
	const parts = unzipSync(await readFile(source));
	const slide = "ppt/slides/slide1.xml";
	const xml = strFromU8(parts[slide]);
	assert.match(xml, /<p:sld[\s>]/);
	parts[slide] = strToU8(xml.replace(/<p:sld(?=[\s>])/, '<p:sld show="0"'));
	await writeFile(source, zipSync(parts));
	const original = await readFile(source);
	const result = await executeFiller(
		{ format: "pdf", action: "export", path: "source.pptx", output: "result.pdf" },
		dir,
	);
	assert.equal(result.details.pageCount, 1);
	assert.equal((result.details.backend as { name: string }).name, "LibreOffice");
	const pdf = await extractLiteParse(join(dir, "result.pdf"), { firstPage: 1, lastPage: 1 });
	assert.match(pdf.pages[0].text, /Visible synthetic slide/);
	assert.doesNotMatch(pdf.pages[0].text, /Hidden synthetic slide/);
	assert.deepEqual(await readFile(source), original);
});
