import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import {
	chmod,
	lstat,
	mkdir,
	mkdtemp,
	readdir,
	readFile,
	rm,
	truncate,
	writeFile,
} from "node:fs/promises";
import { tmpdir } from "node:os";
import { delimiter, join } from "node:path";
import test from "node:test";
import { PDFDocument } from "@cantoo/pdf-lib";
import { unzipSync, zipSync } from "fflate";
import { executeFiller } from "../src/index.js";
import { exportOfficePdf } from "../src/office-export.js";
import { packOfficePackage } from "../src/ooxml.js";
import { runCommand } from "../src/process.js";
import { stageXlsxPrint } from "../src/xlsx-print-stage.js";
import { MAX_GRIDCRAFT_XLSX_BYTES, prepareXlsxPrint } from "../src/xlsx-print.js";

const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const rel = "http://schemas.openxmlformats.org/package/2006/relationships";
const r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const ct = "application/vnd.openxmlformats-officedocument.spreadsheetml";
const area = (value: string, scope = ' localSheetId="0"') =>
	`<definedName name="_xlnm.Print_Area"${scope}>${value}</definedName>`;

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
			`<worksheet xmlns="${main}">${i === 0 ? '<cols><col min="2" max="2" width="10" hidden="1"/></cols>' : ""}<sheetData>${data}</sheetData>${i === 0 ? '<autoFilter ref="A1:A4"><filterColumn colId="0"><filters><filter val="VisibleFirst"/><filter val="3"/><filter val="OutsideFirst"/></filters></filterColumn></autoFilter>' : ""}</worksheet>`;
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
	const cli = join(dir, "gridcraft-cli");
	const env = { PATH: dir, FIXTURE: join(dir, "test.pdf"), LOG: join(dir, "args.json") };
	const pdf = await PDFDocument.create();
	pdf.addPage();
	pdf.addPage();
	await writeFile(env.FIXTURE, await pdf.save());
	await writeFile(output, "prior output");
	await writeFile(input, workbook());
	await writeFile(
		join(dir, "libreoffice"),
		`#!/bin/sh
if [ "$1" = --version ]; then echo 'LibreOffice 26.8.3.1 PRIVATE'; exit 0; fi
/bin/cp "$FIXTURE" source.pdf
`,
		{ mode: 0o755 },
	);
	return { dir, input, output, cli, env };
}

function stub() {
	return `#!${process.execPath}
const fs = require('node:fs');
const args = process.argv.slice(2), mode = process.env.MODE;
if (args[0] === '--version') {
  console.log(mode === 'version' ? 'PRIVATE' : 'gridcraft-cli 0.20.0'); process.exit(0);
}
fs.writeFileSync(process.env.LOG, JSON.stringify({args, cwd: process.cwd()}));
if (mode === 'exit') { console.error('PRIVATE'); process.exit(4); }
if (mode === 'timeout') setInterval(() => {}, 1000);
if (mode === 'stderr') console.error('PRIVATE');
if (mode === 'noPdf' || mode === 'timeout') return;
if (mode === 'badPdf') fs.writeFileSync('source.pdf', 'PRIVATE');
else fs.copyFileSync(process.env.FIXTURE, 'source.pdf');
const result = (command, result) => console.log(JSON.stringify({command, result}));
result('file.open', {sheets:['First','Other Sheet'], warnings:mode === 'warning' ? ['PRIVATE'] : []});
const pages = mode === 'extraPage' ? 3 : mode === 'limit' ? 2000 : 2;
const second = mode === 'skipSheet' ? 'First' : 'Other Sheet';
const pageList = Array.from({length: pages}, (_, i) => ({page:i+1,sheet:i === 0 ? 'First' : second,range:'A1'}));
result('file.printPreview', {pages,pageList});
result('file.exportPdf', {pages, bytes:fs.statSync('source.pdf').size, path:'source.pdf'});
`;
}

test("XLSX uses default or explicit GridCraft, stages neutral JSON arguments, and returns metadata only", async (t) => {
	const { input, output, cli, env } = await setup(t);
	await writeFile(cli, stub(), { mode: 0o755 });
	const source = await readFile(input);
	for (const backend of [undefined, "gridcraft"] as const) {
		const result = await exportOfficePdf(input, output, { env, backend });
		assert.deepEqual(result.backend, { name: "GridCraft", version: "gridcraft-cli 0.20.0" });
		assert.equal(result.backendSelection, backend ? "explicit" : "default");
		assert.equal(result.pageCount, 2);
		assert.match(result.warnings.join(" "), /recalculate.*differ.*Hidden or filtered/);
		assert.doesNotMatch(JSON.stringify(result), /First|Other Sheet|VisibleFirst|source\.xlsx/);
		const { args, cwd } = JSON.parse(await readFile(env.LOG, "utf8"));
		assert.deepEqual(args, [
			"run",
			"--cmd",
			'file.open={"path":"source.xlsx"}',
			"--cmd",
			'file.printPreview={"sheets":"all"}',
			"--cmd",
			'file.exportPdf={"path":"source.pdf","sheets":"all"}',
		]);
		await assert.rejects(lstat(cwd), /ENOENT/);
		assert.deepEqual(await readFile(input), source);
		assert.equal((await lstat(output)).mode & 0o777, 0o600);
	}
});

test("XLSX LibreOffice fallback requires an absent GridCraft executable and no explicit choice", {
	skip: process.platform === "win32",
}, async (t) => {
	const { input, output, cli, env } = await setup(t);
	// Use invalid XLSX bytes: the fallback and explicit LO are not subject to the GridCraft guard.
	await writeFile(input, "fixture");
	const fallback = await exportOfficePdf(input, output, { env });
	assert.equal(fallback.backendSelection, "missing-gridcraft");
	assert.deepEqual(fallback.backend, { name: "LibreOffice", version: "LibreOffice 26.8.3.1" });
	assert.match(fallback.warnings.join(" "), /not found.*instead.*hidden/);
	await assert.rejects(
		exportOfficePdf(input, output, { env, backend: "gridcraft" }),
		/gridcraft-cli.*not found/,
	);
	await writeFile(cli, "#!/missing-interpreter\n", { mode: 0o755 });
	await assert.rejects(exportOfficePdf(input, output, { env }), /GridCraft version probe failed/);
	await chmod(cli, 0o644);
	await assert.rejects(exportOfficePdf(input, output, { env }), /GridCraft version probe failed/);
	const explicit = await exportOfficePdf(input, output, { env, backend: "libreoffice" });
	assert.equal(explicit.backendSelection, "explicit");
	assert.doesNotMatch(explicit.warnings.join(" "), /GridCraft/);
});

test("An ambiguous PATH cannot authorize automatic LibreOffice fallback", {
	skip: process.platform === "win32",
}, async (t) => {
	const { dir, input, output, env } = await setup(t);
	for (const entry of ["./bin", ""]) {
		await assert.rejects(
			exportOfficePdf(input, output, { env: { ...env, PATH: `${entry}${delimiter}${dir}` } }),
			/GridCraft version probe failed/,
		);
		assert.equal(await readFile(output, "utf8"), "prior output");
	}
});

test("XLSX LibreOffice rejects oversized PDFs for fallback and explicit export", async (t) => {
	const { dir, input, output, env } = await setup(t);
	await writeFile(
		join(dir, "libreoffice"),
		`#!${process.execPath}
const fs = require('node:fs');
if (process.argv[2] === '--version') console.log('LibreOffice 26.8.3.1');
else {
  fs.writeFileSync('source.pdf', '');
  fs.truncateSync('source.pdf', 128 * 1024 * 1024 + 1);
}
`,
		{ mode: 0o755 },
	);
	for (const backend of [undefined, "libreoffice"] as const) {
		await assert.rejects(
			exportOfficePdf(input, output, { env, backend }),
			/LibreOffice PDF exceeds the 128 MiB validation limit/,
		);
		assert.equal(await readFile(output, "utf8"), "prior output");
	}
});

test("GridCraft staging preserves member bytes and bounds print metadata", async (t) => {
	const { dir, input } = await setup(t);
	const staged = join(dir, "stage");
	await mkdir(staged, { mode: 0o700 });
	const parts = unzipSync(workbook());
	// Exercise both stored and deflated inputs, independent of the renderer.
	for (const level of [0, 6] as const) {
		await writeFile(input, zipSync(parts, { level }));
		const output = join(staged, `source-${level}.xlsx`);
		const stage = level === 0 ? stageXlsxPrint : prepareXlsxPrint;
		assert.deepEqual(await stage(input, output), [
			{ name: "First", visible: true },
			{ name: "Other Sheet", visible: true },
		]);
		assert.deepEqual(unzipSync(await readFile(output)), parts);
		assert.equal((await lstat(output)).mode & 0o777, 0o600);
	}
	await assert.rejects(
		prepareXlsxPrint(input, join(staged, "timed-out.xlsx"), { timeoutMs: 1 }),
		/timed out/,
	);
	const oversized = workbook(" ".repeat(4 * 1024 * 1024));
	await writeFile(input, oversized);
	await assert.rejects(prepareXlsxPrint(input, join(staged, "too-large.xlsx")), /Unsupported/);
});

test("GridCraft refuses corrupt member CRCs and lengths before conversion", async (t) => {
	const { input, output, cli, env } = await setup(t);
	await writeFile(cli, stub(), { mode: 0o755 });
	for (const corruption of ["crc", "short", "long"]) {
		const bytes = Buffer.from(workbook());
		// Use a non-metadata member so XML parsing cannot mask an integrity failure.
		let central = bytes.readUInt32LE(bytes.length - 6);
		while (
			bytes.subarray(central + 46, central + 46 + bytes.readUInt16LE(central + 28)).toString() !==
			"xl/worksheets/s0.xml"
		) {
			assert.equal(bytes.readUInt32LE(central), 0x02014b50);
			central +=
				46 +
				bytes.readUInt16LE(central + 28) +
				bytes.readUInt16LE(central + 30) +
				bytes.readUInt16LE(central + 32);
		}
		const local = bytes.readUInt32LE(central + 42);
		assert.equal(bytes.readUInt16LE(central + 10), 8);
		if (corruption === "crc") {
			const crc = bytes.readUInt32LE(central + 16) ^ 1;
			bytes.writeUInt32LE(crc >>> 0, central + 16);
			bytes.writeUInt32LE(crc >>> 0, local + 14);
		} else {
			const length = bytes.readUInt32LE(central + 24) + (corruption === "short" ? -1 : 1);
			bytes.writeUInt32LE(length, central + 24);
			bytes.writeUInt32LE(length, local + 22);
		}
		await writeFile(input, bytes);
		await assert.rejects(
			exportOfficePdf(input, output, { env }),
			/refused unsupported or ambiguous XLSX/,
			corruption,
		);
		assert.equal(await readFile(output, "utf8"), "prior output");
		await assert.rejects(lstat(env.LOG), /ENOENT/);
	}
});

test("GridCraft refuses ambiguous areas and workbook mappings before conversion", async (t) => {
	const { dir, input, output, cli, env } = await setup(t);
	await writeFile(cli, stub(), { mode: 0o755 });
	const ranges = [
		area("First!$A$1,First!$A$4"),
		area("First!$A$1&#44;First!$A$4"),
		area("First!$A$1", ""),
		area("First!$A$1", ' localSheetId="2"'),
		area("First!$A$1") + area("First!$A$4"),
		area("'Other Sheet'!$A$1"),
		area("First!$A:$B"),
		area("OFFSET(First!$A$1,0,0,4,1)"),
		area("First!$B$2:$A$1"),
		area("First!$XFE$1"),
		area("First!$A$1048577"),
		area("<![CDATA[First!$A$1]]>"),
		area("First!$A$1").replace("<definedName", '<definedName xmlns="urn:not-sheetml"'),
		`</definedNames><definedNames>${area("First!$A$1")}`,
	];
	const inputs = ranges.map((names) => workbook(names));
	for (const change of [
		(xml: Record<string, string>) => {
			xml["_rels/.rels"] = xml["_rels/.rels"].replace("xl/workbook.xml", "xl/other.xml");
		},
		(xml: Record<string, string>) => {
			xml["xl/workbook.xml"] = xml["xl/workbook.xml"].replace("</sheets>", "</sheets><extLst/>");
		},
		(xml: Record<string, string>) => {
			xml["xl/_rels/workbook.xml.rels"] = xml["xl/_rels/workbook.xml.rels"].replace("rId1", "rId0");
		},
		(xml: Record<string, string>) => {
			xml["xl/_rels/workbook.xml.rels"] = xml["xl/_rels/workbook.xml.rels"].replace(
				"worksheets/s1.xml",
				"worksheets/s0.xml",
			);
		},
		(xml: Record<string, string>) => {
			xml["xl/Workbook.xml"] = xml["xl/workbook.xml"];
		},
	])
		inputs.push(workbook("", false, change));
	for (const bytes of inputs) {
		await writeFile(input, bytes);
		await assert.rejects(
			exportOfficePdf(input, output, { env }),
			/refused unsupported or ambiguous XLSX print layout/,
		);
		assert.equal(await readFile(output, "utf8"), "prior output");
	}
	await truncate(input, MAX_GRIDCRAFT_XLSX_BYTES + 1);
	await assert.rejects(exportOfficePdf(input, output, { env }), /128 MiB validation limit/);
	assert.equal(await readFile(output, "utf8"), "prior output");
	await assert.rejects(lstat(env.LOG), /ENOENT/);
	assert.ok(!(await readdir(dir)).some((name) => name.startsWith(".pi-filler")));
});

test("GridCraft errors and unverifiable plans do not publish or fall back", async (t) => {
	const { input, output, cli, env } = await setup(t);
	await writeFile(cli, stub(), { mode: 0o755 });
	for (const [mode, error] of [
		["version", /version probe/],
		["exit", /conversion failed \(exit 4\)/],
		["timeout", /timed out/],
		["noPdf", /valid nonempty PDF/],
		["badPdf", /valid nonempty PDF/],
		["extraPage", /matching the reported page count/],
		["stderr", /could not verify/],
		["warning", /could not verify/],
		["limit", /could not verify/],
		["skipSheet", /could not verify/],
	] as const) {
		await assert.rejects(
			exportOfficePdf(input, output, {
				env: { ...env, MODE: mode },
				...(mode === "timeout" ? { timeoutMs: 2500 } : {}),
			}),
			(err: unknown) => {
				assert.ok(err instanceof Error);
				assert.match(err.message, error);
				assert.doesNotMatch(err.message, /PRIVATE|First|source\.xlsx/);
				return true;
			},
		);
		assert.equal(await readFile(output, "utf8"), "prior output");
	}
	await writeFile(input, workbook(area("First!$A$1:$A$4")));
	await assert.rejects(exportOfficePdf(input, output, { env }), /could not verify/);
	assert.equal(await readFile(output, "utf8"), "prior output");
});

test("real GridCraft XLSX export checks all sheets, visibility, and print areas", async (t) => {
	for (const executable of ["gridcraft-cli", "pdftotext"]) {
		const probe = spawnSync(executable, ["--version"]);
		if (probe.error) {
			if (process.env.PI_FILLER_REQUIRE_GRIDCRAFT === "1") throw probe.error;
			return t.skip(`${executable} unavailable`);
		}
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
		assert.doesNotMatch(result.text, /VisibleFirst|VisibleOther|Other Sheet|925/);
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
			area("'Other Sheet'!$A$1", ' localSheetId="2"') +
			area("SecretOne!$A$1", ' localSheetId="1"') +
			area("SecretTwo!$A$1", ' localSheetId="3"'),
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
	await writeFile(input, workbook(area("First!$A$1:$A$1,First!$A$4:$A$4")));
	await assert.rejects(
		exportOfficePdf(input, output),
		/refused unsupported or ambiguous XLSX print layout/,
	);
	assert.deepEqual(await readFile(output), prior);
});

test("real LibreOffice remains an explicit XLSX export option for a disjoint print area", async (t) => {
	for (const executable of ["libreoffice", "pdftotext"]) {
		if (spawnSync(executable, ["--version"]).error) return t.skip(`${executable} unavailable`);
	}
	const { input, output } = await setup(t);
	await writeFile(
		input,
		workbook(
			area("First!$A$1:$A$1,First!$A$4:$A$4") + area("'Other Sheet'!$A$1", ' localSheetId="1"'),
		),
	);
	const result = await exportOfficePdf(input, output, { backend: "libreoffice" });
	assert.equal(result.backend.name, "LibreOffice");
	assert.equal(result.backendSelection, "explicit");
	assert.equal(result.pageCount, 3);
	const text = await runCommand("pdftotext", [output, "-"]);
	assert.equal(text.code, 0);
	for (const marker of ["VisibleFirst", "OutsideFirst", "VisibleOther"])
		assert.ok(text.stdout.includes(marker), `missing synthetic marker ${marker}`);
});
