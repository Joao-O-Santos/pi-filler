import { readFile } from "node:fs/promises";
import { unzipSync } from "fflate";
import { children, is, parse } from "./docx-package.js";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const WORKBOOK = "xl/workbook.xml";

// GridCraft 0.20.0 silently keeps only the first area. Its importer also
// splits on commas in quoted sheet names. Check print names, not cell data.
export async function checkGridCraftPrintAreas(path: string) {
	const parts = unzipSync(await readFile(path), { filter: (part) => part.name === WORKBOOK });
	const workbook = parse(parts[WORKBOOK], "workbook");
	if (!is(workbook, MAIN, "workbook")) throw new Error();
	const sheets = children(workbook, MAIN, "sheets").flatMap((node) =>
		children(node, MAIN, "sheet"),
	);
	const names = children(workbook, MAIN, "definedNames").flatMap((node) =>
		children(node, MAIN, "definedName"),
	);
	const seen = new Set<number>();
	for (const node of names) {
		if (node.attrs["@_name"]?.toLowerCase() !== "_xlnm.print_area") continue;
		const scope = node.attrs["@_localSheetId"] ?? "";
		const index = Number(scope);
		const value = node.children.map((entry) => entry["#text"] ?? "").join("");
		const area =
			/^(?:'((?:[^']|'')+)'|([^'!\s]+))!\$[A-Z]{1,3}\$[1-9]\d*(?::\$[A-Z]{1,3}\$[1-9]\d*)?$/.exec(
				value,
			);
		if (
			!/^\d+$/.test(scope) ||
			seen.has(index) ||
			!area ||
			value.includes(",") ||
			(area[1]?.replaceAll("''", "'") ?? area[2]) !== sheets[index]?.attrs["@_name"]
		)
			throw new Error();
		seen.add(index);
	}
}
