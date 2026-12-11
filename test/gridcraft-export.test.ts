import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtemp, readFile, rm, stat, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { PDFDocument } from "@cantoo/pdf-lib";
import { executeFiller } from "../src/index.js";
import { exportOfficePdf } from "../src/office-export.js";
import { packOfficePackage } from "../src/ooxml.js";
import { runCommand } from "../src/process.js";

const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const rel = "http://schemas.openxmlformats.org/package/2006/relationships";
const r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const ct = "application/vnd.openxmlformats-officedocument.spreadsheetml";
const area = (value: string, index = 0) =>
	`<definedName name="_xlnm.Print_Area" localSheetId="${index}">${value}</definedName>`;
const disjoint = "First!$A$1:$A$1,First!$A$4:$A$4";

function workbook(
	definedNames = "",
	hidden = false,
	change?: (xml: Record<string, string>) => void,
) {
	const names = hidden
		? ["First", "SecretOne", "Other Sheet", "SecretTwo"]
		: ["First", "Other Sheet"];
	const xml: Record<string, string> = {
		"[Content_Types].xml": `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${ct}.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="${ct}.styles+xml"/>${names.map((_, i) => `<Override PartName="/xl/worksheets/s${i}.xml" ContentType="${ct}.worksheet+xml"/>`).join("")}</Types>`,
		"_rels/.rels": `<Relationships xmlns="${rel}"><Relationship Id="rId1" Type="${r}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
		"xl/workbook.xml": `<workbook xmlns="${main}" xmlns:r="${r}"><bookViews><workbookView activeTab="${hidden ? 2 : 1}"/></bookViews><sheets>${names.map((name, i) => `<sheet name="${name}" sheetId="${i + 1}" r:id="rId${i}"${i === 3 ? ' state="veryHidden"' : hidden && i === 1 ? ' state="hidden"' : ""}/>`).join("")}</sheets><definedNames>${definedNames}</definedNames><calcPr calcMode="manual"/></workbook>`,
		"xl/styles.xml": `<styleSheet xmlns="${main}"><fonts count="1"><font/></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs></styleSheet>`,
		"xl/_rels/workbook.xml.rels": `<Relationships xmlns="${rel}"><Relationship Id="styles" Type="${r}/styles" Target="styles.xml"/>${names.map((_, i) => `<Relationship Id="rId${i}" Type="${r}/worksheet" Target="worksheets/s${i}.xml"/>`).join("")}</Relationships>`,
	};
	for (const [i, name] of names.entries()) {
		const cell = (at: string, text: string) =>
			`<c r="${at}" t="inlineStr"><is><t>${text}</t></is></c>`;
		const data =
			i === 0
				? `<row r="1">${cell("A1", "VisibleFirst")}${cell("B1", "HiddenColumn")}</row><row r="2" hidden="1">${cell("A2", "HiddenRow")}</row><row r="3"><c r="A3"><f>1+2</f><v>925</v></c></row><row r="4">${cell("A4", "OutsideFirst")}</row>`
				: `<row r="1">${cell("A1", name === "Other Sheet" ? "VisibleOther" : name)}</row>`;
		xml[`xl/worksheets/s${i}.xml`] =
			`<worksheet xmlns="${main}">${i === 0 ? '<cols><col min="2" max="2" width="10" hidden="1"/></cols>' : ""}<sheetData>${data}</sheetData></worksheet>`;
	}
	change?.(xml);
	return packOfficePackage(
		Object.fromEntries(Object.entries(xml).map(([k, v]) => [k, Buffer.from(v)])),
	);
}

async function setup(t: test.TestContext) {
	const dir = await mkdtemp(join(tmpdir(), 'pi-filler-gridcraft-"-'));
	t.after(() => rm(dir, { recursive: true, force: true }));
	const input = join(dir, "workbook.xlsx"),
		output = join(dir, "output.pdf");
	await writeFile(output, "prior output");
	await writeFile(input, workbook());
	return { dir, input, output };
}

test("GridCraft failures keep diagnostics private and never replace the old PDF or fall back", async (t) => {
	const { dir, input, output } = await setup(t);
	const cli = join(dir, "gridcraft-cli");
	const env = { PATH: dir, LOG: join(dir, "cwd"), FIXTURE: join(dir, "fixture.pdf") };
	const pdf = await PDFDocument.create();
	pdf.addPage();
	await writeFile(env.FIXTURE, await pdf.save());
	await writeFile(
		join(dir, "libreoffice"),
		`#!/bin/sh\necho 'LibreOffice 26.8.3.1'\n/bin/cp "$FIXTURE" source.pdf\n`,
		{ mode: 0o755 },
	);
	await assert.rejects(
		exportOfficePdf(input, output, { env, backend: "gridcraft" }),
		/gridcraft-cli.*not found/,
	);
	await writeFile(
		cli,
		`#!${process.execPath}
const fs = require('node:fs');
if (process.argv[2] === '--version') {
  console.log(process.env.MODE === 'version' ? 'PRIVATE' : 'gridcraft-cli 0.20.0');
  process.exit(0);
}
fs.writeFileSync(process.env.LOG, process.cwd());
console.error('PRIVATE');
if (process.env.MODE === 'exit') process.exit(4);
console.log(JSON.stringify({command: 'file.open', result: {warnings: process.env.MODE === 'warning' ? ['PRIVATE'] : []}}));
fs.writeFileSync('source.pdf', 'PRIVATE');
`,
		{ mode: 0o755 },
	);
	for (const [mode, reason] of [
		["version", /version probe/],
		["exit", /conversion failed \(exit 4\)/],
		["warning", /import warning/],
		["badPdf", /valid nonempty PDF/],
	] as const) {
		await assert.rejects(
			exportOfficePdf(input, output, { env: { ...env, MODE: mode } }),
			(error: Error) => {
				assert.match(error.message, reason);
				assert.doesNotMatch(error.message, /PRIVATE|First|source\.xlsx/);
				return true;
			},
		);
		assert.equal(await readFile(output, "utf8"), "prior output");
	}
	await assert.rejects(stat(await readFile(env.LOG, "utf8")), /ENOENT/);
	await writeFile(cli, "#!/missing-interpreter\n");
	await assert.rejects(exportOfficePdf(input, output, { env }), /GridCraft version probe failed/);
	assert.equal(await readFile(output, "utf8"), "prior output");
});

test("real GridCraft XLSX export renders synthetic sheets and refuses unsupported print areas", async (t) => {
	for (const executable of ["gridcraft-cli", "pdftotext"]) {
		const probe = spawnSync(executable, [executable === "pdftotext" ? "-v" : "--version"]);
		if (probe.error) {
			if (process.env.PI_FILLER_REQUIRE_GRIDCRAFT === "1") throw probe.error;
			return t.skip(`${executable} unavailable`);
		}
		assert.equal(probe.status, 0);
	}
	const { dir, input, output } = await setup(t);
	const convert = async (explicit = false, pages = 2) => {
		const result = await executeFiller(
			{
				format: "pdf",
				action: "export",
				path: input,
				output,
				...(explicit ? { export_backend: "gridcraft" } : {}),
			},
			dir,
		);
		assert.equal(result.details.pageCount, pages);
		assert.equal(result.details.backendSelection, explicit ? "explicit" : "default");
		assert.match(result.text, /gridcraft-cli \d+\.\d+\.\d+/);
		assert.match(result.text, /does not guarantee content coverage/);
		assert.doesNotMatch(JSON.stringify(result), /VisibleFirst|VisibleOther|Other Sheet|925/);
		const text = await runCommand("pdftotext", [output, "-"]);
		assert.equal(text.code, 0);
		return text.stdout.toString("utf8").split("\f");
	};
	const ordinary = await convert();
	assert.match(ordinary[0], /VisibleFirst[\s\S]*\b3\b[\s\S]*OutsideFirst/);
	assert.doesNotMatch(ordinary[0], /925|HiddenRow|HiddenColumn|VisibleOther/);
	assert.match(ordinary[1], /VisibleOther/);
	const limited = workbook(
		area("First!$A$1:$B$3") +
			area("'Other Sheet'!$A$1", 2) +
			area("SecretOne!$A$1", 1) +
			area("SecretTwo!$A$1", 3),
		true,
	);
	await writeFile(input, limited);
	const [first, second, tail] = await convert(true);
	assert.match(first, /VisibleFirst/);
	assert.match(second, /VisibleOther/);
	assert.doesNotMatch(first + second + tail, /Secret|HiddenRow|HiddenColumn|OutsideFirst/);
	assert.deepEqual(await readFile(input), Buffer.from(limited));
	await writeFile(
		input,
		workbook(area("First!$A$1:$A$80"), false, (xml) => {
			xml["xl/worksheets/s0.xml"] = xml["xl/worksheets/s0.xml"].replace(
				"</sheetData>",
				'<row r="80"><c r="A80" t="inlineStr"><is><t>LastBand</t></is></c></row></sheetData>',
			);
		}),
	);
	const [band1, band2, other] = await convert(false, 3);
	assert.match(band1, /VisibleFirst/);
	assert.match(band2, /LastBand/);
	assert.match(other, /VisibleOther/);
	const prior = await readFile(output);
	for (const value of [disjoint, disjoint.replace(",", "&#44;")]) {
		await writeFile(input, workbook(area(value)));
		await assert.rejects(exportOfficePdf(input, output), /disjoint.*no fallback/);
		assert.deepEqual(await readFile(output), prior);
	}

	// GridCraft reports the missing worksheet as an import warning, not a failing exit.
	await writeFile(
		input,
		workbook("", false, (xml) => {
			delete xml["xl/worksheets/s0.xml"];
		}),
	);
	await assert.rejects(exportOfficePdf(input, output), (error: Error) => {
		assert.match(error.message, /GridCraft reported an import warning/);
		assert.doesNotMatch(error.message, /First|worksheets|source\.xlsx/);
		return true;
	});
	assert.deepEqual(await readFile(output), prior);
});

test("real LibreOffice exports a disjoint area explicitly and as missing-GridCraft fallback", async (t) => {
	for (const executable of ["libreoffice", "pdftotext"]) {
		if (spawnSync(executable, ["--version"]).error) return t.skip(`${executable} unavailable`);
	}
	const { dir, input, output } = await setup(t);
	await writeFile(
		join(dir, "libreoffice"),
		'#!/bin/sh\nPATH="$SYSTEM_PATH"; export PATH\nexec libreoffice "$@"\n',
		{ mode: 0o755 },
	);
	const env = { ...process.env, PATH: `:${dir}`, SYSTEM_PATH: process.env.PATH };
	const source = workbook(area(disjoint) + area("'Other Sheet'!$A$1", 1));
	await writeFile(input, source);
	for (const backend of ["libreoffice", undefined] as const) {
		const result = await exportOfficePdf(input, output, { backend, env });
		assert.equal(result.backend.name, "LibreOffice");
		assert.equal(result.backendSelection, backend ? "explicit" : "missing-gridcraft");
		assert.equal(result.pageCount, 3);
		if (!backend) assert.match(result.warnings.join(" "), /GridCraft was not found.*LibreOffice/);
		assert.doesNotMatch(JSON.stringify(result), /VisibleFirst|VisibleOther|Other Sheet|925/);
		const text = await runCommand("pdftotext", [output, "-"]);
		assert.equal(text.code, 0);
		for (const marker of ["VisibleFirst", "OutsideFirst", "VisibleOther"])
			assert.ok(text.stdout.includes(marker), `missing synthetic marker ${marker}`);
	}
	assert.deepEqual(await readFile(input), Buffer.from(source));
});
