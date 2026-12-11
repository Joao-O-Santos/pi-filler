import { createReadStream } from "node:fs";
import { writeFile } from "node:fs/promises";
import { buffer } from "node:stream/consumers";
import { unzipSync, zipSync } from "fflate";
import { CT, type Element, elements, is, parse, R, REL } from "./docx-package.js";
import { parseCellAddress } from "./xlsx.js";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const WORKBOOK = "xl/workbook.xml";
export const MAX_GRIDCRAFT_XLSX_BYTES = 128 * 1024 * 1024;
const MAX_PARTS = 16_384;
const MAX_METADATA_BYTES = 4 * 1024 * 1024;
// GridCraft 0.20.0 truncates its print plan at 2,000 pages without an error.
const PAGE_CEILING = 2000;

function refuse(): never {
	throw new Error("Unsupported or ambiguous XLSX print layout");
}

function items(node: Element, namespace: string, name: string): Element[] {
	const list = elements(node.children, node.ns);
	if (list.some((item) => item.name !== name || !is(item, namespace, name))) refuse();
	return list;
}

function relationships(root: Element) {
	if (root.name !== "Relationships" || !is(root, REL, "Relationships")) refuse();
	const entries = new Map<string, { target: string; type: string }>();
	for (const node of items(root, REL, "Relationship")) {
		const { "@_Id": id, "@_Type": type, "@_Target": target, "@_TargetMode": mode } = node.attrs;
		if (!id || entries.has(id) || !type || !target || (mode !== undefined && mode !== "Internal"))
			refuse();
		// The reader matches attributes by local name. Reject aliases, even in foreign namespaces.
		if (Object.keys(node.attrs).some((key) => !/^@_(?:Id|Type|Target|TargetMode)$/.test(key)))
			refuse();
		entries.set(id, { target, type });
	}
	return entries;
}

function rectangle(start: string, end = start) {
	const a = parseCellAddress(start),
		b = parseCellAddress(end);
	if (a.row > b.row || a.column > b.column) refuse();
	return { top: a.row, left: a.column, bottom: b.row, right: b.column };
}

type Rectangle = ReturnType<typeof rectangle>;

function parsePrintArea(value: string, name: string): Rectangle {
	// GridCraft's importer splits on the first comma, even inside a quoted sheet name.
	const m =
		/^(?:'((?:[^']|'')+)'|([^'!\s]+))!(\$[A-Z]{1,3}\$[1-9]\d*)(?::(\$[A-Z]{1,3}\$[1-9]\d*))?$/.exec(
			value,
		);
	if (!m || value.includes(",") || (m[1]?.replaceAll("''", "'") ?? m[2]) !== name) refuse();
	return rectangle(m[3].replaceAll("$", ""), m[4]?.replaceAll("$", ""));
}

interface PrintSheet {
	name: string;
	visible: boolean;
	area?: Rectangle;
}

// Parse only the XML metadata that selects what prints. Rewrite the private
// archive using the checked ZIP member view rather than passing the original
// ZIP filename encodings and local/central-directory metadata to GridCraft.
export async function prepareXlsxPrint(
	path: string,
	renderInput: string,
	signal?: AbortSignal,
): Promise<PrintSheet[]> {
	// The inclusive end also detects growth past the limit after the caller's stat.
	const input = await buffer(createReadStream(path, { end: MAX_GRIDCRAFT_XLSX_BYTES, signal }));
	if (input.length > MAX_GRIDCRAFT_XLSX_BYTES) refuse();
	const parts = new Map<string, string>();
	let expandedSize = 0;
	const metadata = new Set([
		WORKBOOK,
		"_rels/.rels",
		"xl/_rels/workbook.xml.rels",
		"[Content_Types].xml",
	]);
	const pkg = unzipSync(input, {
		filter({ name, originalSize, size, compression }) {
			const lower = name.toLowerCase();
			expandedSize += originalSize;
			if (
				parts.size >= MAX_PARTS ||
				expandedSize > MAX_GRIDCRAFT_XLSX_BYTES ||
				(compression === 0 && size !== originalSize) ||
				(metadata.has(name) && originalSize > MAX_METADATA_BYTES) ||
				parts.has(lower) ||
				(name !== "[Content_Types].xml" && !/^[\w./-]+$/.test(name)) ||
				name.startsWith("/") ||
				name.split("/").some((part) => part === "." || part === "..") ||
				name.includes("//") ||
				/(?:^|\/)(?:externallinks\/|vbaproject[^/]*|macrosheets\/|_xmlsignatures\/)/.test(lower) ||
				name === "__proto__"
			)
				refuse();
			parts.set(lower, name);
			return true;
		},
	});
	if (
		Object.keys(pkg).length !== parts.size ||
		Object.values(pkg).reduce((size, bytes) => size + bytes.length, 0) !== expandedSize
	)
		refuse();
	const types = parse(pkg["[Content_Types].xml"], "package content types");
	if (types.name !== "Types" || !is(types, CT, "Types")) refuse();
	const declarations = elements(types.children, types.ns);
	const workbookTypes = declarations.filter(
		(node) => node.attrs["@_PartName"]?.toLowerCase() === `/${WORKBOOK}`,
	);
	if (
		workbookTypes.length !== 1 ||
		!is(workbookTypes[0], CT, "Override") ||
		workbookTypes[0].attrs["@_PartName"] !== `/${WORKBOOK}` ||
		workbookTypes[0].attrs["@_ContentType"] !==
			"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" ||
		declarations.some(
			(node) =>
				!["Override", "Default"].includes(node.name) ||
				!is(node, CT, node.name) ||
				Object.keys(node.attrs).some(
					(key) => !/^@_(?:PartName|ContentType|Extension)$/.test(key),
				) ||
				/macroenabled|vbaproject/i.test(node.attrs["@_ContentType"] ?? ""),
		)
	)
		refuse();
	const rootRels = relationships(parse(pkg["_rels/.rels"], "package relationships"));
	const documents = [...rootRels.values()].filter(({ type }) => /\/officeDocument$/i.test(type));
	if (
		documents.length !== 1 ||
		documents[0].type !== `${R}/officeDocument` ||
		![WORKBOOK, `/${WORKBOOK}`].includes(documents[0].target)
	)
		refuse();
	const workbook = parse(pkg[WORKBOOK], "workbook");
	if (workbook.name !== "workbook" || !is(workbook, MAIN, "workbook")) refuse();
	const top = elements(workbook.children, workbook.ns);
	const sheetLists = top.filter((node) => is(node, MAIN, "sheets"));
	const nameLists = top.filter((node) => is(node, MAIN, "definedNames"));
	if (
		sheetLists.length !== 1 ||
		nameLists.length > 1 ||
		top.some(
			(node) =>
				node.name.includes(":") ||
				!is(node, MAIN, node.name) ||
				["AlternateContent", "customWorkbookViews", "extLst", "externalReferences"].includes(
					node.name,
				),
		)
	)
		refuse();
	const rels = relationships(parse(pkg["xl/_rels/workbook.xml.rels"], "workbook relationships"));
	const usedParts = new Set<string>(),
		names = new Set<string>(),
		ids = new Set<string>();
	const sheets = items(sheetLists[0], MAIN, "sheet").map((node): PrintSheet => {
		const { "@_name": name, "@_state": state = "visible", "@_sheetId": id } = node.attrs;
		const ridKey = Object.keys(node.attrs).filter((key) => /^@_[^:]+:id$/.test(key));
		const rid = ridKey[0];
		const rel = rels.get(node.attrs[rid]);
		const target = rel?.target.replace(/^\/xl\//, "");
		if (
			!name ||
			names.has(name.toLowerCase()) ||
			!/^[1-9]\d*$/.test(id) ||
			ids.has(id) ||
			ridKey.length !== 1 ||
			node.ns[rid.slice(2).split(":")[0]] !== R ||
			!rel ||
			rel.type !== `${R}/worksheet` ||
			!target ||
			!/^worksheets\/[\w.-]+\.xml$/.test(target) ||
			parts.get(`xl/${target}`.toLowerCase()) !== `xl/${target}` ||
			usedParts.has(target.toLowerCase()) ||
			!["visible", "hidden", "veryHidden"].includes(state) ||
			node.children.length ||
			Object.keys(node.attrs).some((key) => ![rid, "@_name", "@_state", "@_sheetId"].includes(key))
		)
			refuse();
		names.add(name.toLowerCase());
		ids.add(id);
		usedParts.add(target.toLowerCase());
		return { name, visible: state === "visible" };
	});
	if (!sheets.some((sheet) => sheet.visible)) refuse();
	for (const node of nameLists[0] ? items(nameLists[0], MAIN, "definedName") : []) {
		const name = node.attrs["@_name"];
		if (
			!name ||
			node.children.some((entry) => typeof entry["#text"] !== "string") ||
			Object.keys(node.attrs).some((key) => key.includes(":"))
		)
			refuse();
		if (name.toLowerCase() !== "_xlnm.print_area") continue;
		const scope = node.attrs["@_localSheetId"];
		const sheet = sheets[Number(scope)];
		if (!/^(?:0|[1-9]\d*)$/.test(scope) || !sheet || sheet.area) refuse();
		sheet.area = parsePrintArea(node.children.map((entry) => entry["#text"]).join(""), sheet.name);
	}
	signal?.throwIfAborted();
	await writeFile(renderInput, zipSync(pkg, { level: 0 }), { mode: 0o600, signal });
	return sheets;
}

function includes(outer: Rectangle, inner: Rectangle) {
	return (
		outer.left <= inner.left &&
		outer.right >= inner.right &&
		outer.top <= inner.top &&
		outer.bottom >= inner.bottom
	);
}

function cells(r: Rectangle) {
	return (r.right - r.left + 1) * (r.bottom - r.top + 1);
}

// Local CLI metadata only. The preview and export share the same GridCraft
// session and options. Validate sheet order/visibility and that planned bands
// tile each explicit rectangle; this does not certify rendered cell contents.
export function checkGridCraftPrint(
	stdout: string,
	sheets: PrintSheet[],
	pdfBytes: number,
): number {
	const lines = stdout.trim().split("\n");
	if (lines.length !== 3) refuse();
	const [open, preview, output] = lines.map((line) => JSON.parse(line));
	const list = preview?.result?.pageList;
	const count = preview?.result?.pages;
	if (
		open?.command !== "file.open" ||
		!Array.isArray(open.result?.warnings) ||
		open.result.warnings.length !== 0 ||
		!Array.isArray(open.result.sheets) ||
		open.result.sheets.length !== sheets.length ||
		sheets.some(({ name }, i) => open.result.sheets[i] !== name) ||
		preview?.command !== "file.printPreview" ||
		!Array.isArray(list) ||
		count !== list.length ||
		count < 1 ||
		count >= PAGE_CEILING ||
		output?.command !== "file.exportPdf" ||
		output.result?.pages !== count ||
		output.result.path !== "source.pdf" ||
		output.result.bytes !== pdfBytes
	)
		refuse();
	let i = 0;
	for (const { name, area } of sheets.filter((sheet) => sheet.visible)) {
		const start = i;
		const seen: Rectangle[] = [];
		let total = 0;
		while (list[i]?.sheet === name) {
			const { page, range } = list[i++];
			const m = typeof range === "string" && /^([A-Z]+[1-9]\d*)(?::([A-Z]+[1-9]\d*))?$/.exec(range);
			if (page !== i || !m) refuse();
			const band = rectangle(m[1], m[2]);
			if (!area) continue;
			if (
				!includes(area, band) ||
				seen.some(
					(r) =>
						r.left <= band.right &&
						r.right >= band.left &&
						r.top <= band.bottom &&
						r.bottom >= band.top,
				)
			)
				refuse();
			seen.push(band);
			total += cells(band);
		}
		if (start === i || (area && total !== cells(area))) refuse();
	}
	if (i !== list.length) refuse();
	return count;
}
