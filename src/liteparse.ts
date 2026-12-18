import { fileURLToPath } from "node:url";
import { runCommand } from "./process.js";

export interface LiteParsePage {
	pageNum: number;
	text: string;
	markdown: string;
}

export interface LiteParseResult {
	totalPages: number;
	pages: LiteParsePage[];
}

/** Internal PDF extraction; page numbers are physical, one-based and inclusive. */
export async function extractLiteParse(
	path: string,
	options: { firstPage: number; lastPage: number; signal?: AbortSignal },
): Promise<LiteParseResult> {
	const { firstPage, lastPage, signal } = options;
	if (
		!Number.isSafeInteger(firstPage) ||
		!Number.isSafeInteger(lastPage) ||
		firstPage < 1 ||
		lastPage < firstPage ||
		lastPage > 100_000 ||
		lastPage - firstPage >= 100 ||
		Buffer.byteLength(path) > 16_384 ||
		path.length === 0
	) {
		throw new Error("Invalid PDF extraction request");
	}
	const result = await runCommand(
		"node",
		[fileURLToPath(new URL("./liteparse-helper.mjs", import.meta.url))],
		{
			stdin: JSON.stringify({ path, firstPage, lastPage }),
			signal,
			timeoutMs: 30_000,
			maxBufferBytes: 10 * 1024 * 1024,
			hideErrorDiagnostics: true,
		},
	);
	if (result.code === 2)
		throw new Error(
			"LiteParse or its native addon is unavailable; reinstall optional dependencies for a supported platform",
		);
	if (result.code !== 0) throw new Error("PDF extraction failed");
	let parsed: LiteParseResult;
	try {
		parsed = JSON.parse(result.stdout.toString("utf8"));
		if (
			!Number.isSafeInteger(parsed.totalPages) ||
			parsed.totalPages < 1 ||
			!Array.isArray(parsed.pages)
		)
			throw new Error();
		const count = Math.max(0, Math.min(lastPage, parsed.totalPages) - firstPage + 1);
		if (
			parsed.pages.length !== count ||
			parsed.pages.some(
				(page, index) =>
					!page ||
					page.pageNum !== firstPage + index ||
					typeof page.text !== "string" ||
					typeof page.markdown !== "string",
			)
		)
			throw new Error();
	} catch {
		throw new Error("Invalid PDF extraction response");
	}
	return parsed;
}
