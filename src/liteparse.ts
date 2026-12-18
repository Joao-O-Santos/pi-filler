import { fileURLToPath } from "node:url";
import {
	DEFAULT_MAX_BYTES,
	DEFAULT_MAX_LINES,
	type TruncationResult,
} from "@earendil-works/pi-coding-agent";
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

async function runLiteParse(request: object, signal?: AbortSignal, search = false) {
	const result = await runCommand(
		"node",
		[fileURLToPath(new URL("./liteparse-helper.mjs", import.meta.url))],
		{
			stdin: JSON.stringify(request),
			signal,
			timeoutMs: 30_000,
			// JSON can escape a byte as six bytes. Search returns only bounded excerpts.
			maxBufferBytes: search ? 6 * DEFAULT_MAX_BYTES + 1024 : 10 * 1024 * 1024,
			hideErrorDiagnostics: true,
		},
	).catch((error: unknown) => {
		if (error instanceof Error && error.message === "node timed out after 30000ms") {
			throw new Error(
				search
					? "PDF search timed out after 30 seconds; narrow the page range or simplify the query"
					: "PDF extraction batch timed out after 30 seconds; narrow the page range",
			);
		}
		throw error;
	});
	if (result.code === 5) throw new Error("PDF input exceeds 32 MiB; use a smaller PDF file");
	if (result.code === 2)
		throw new Error(
			"LiteParse or its native addon is unavailable; reinstall optional dependencies for a supported platform",
		);
	if (search && result.code === 3) throw new Error("Invalid PDF search regular expression");
	if (search && result.code === 4) throw new Error("PDF exceeds 100000 pages");
	if (result.code !== 0) throw new Error(search ? "PDF search failed" : "PDF extraction failed");
	return result.stdout.toString("utf8");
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
	const output = await runLiteParse({ path, firstPage, lastPage }, signal);
	let parsed: LiteParseResult;
	try {
		parsed = JSON.parse(output);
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

export async function searchLiteParse(
	path: string,
	query: string,
	{
		firstPage = 1,
		lastPage = 100_000,
		signal,
		literal,
		ignoreCase,
	}: {
		firstPage?: number;
		lastPage?: number;
		signal?: AbortSignal;
		literal?: boolean;
		ignoreCase?: boolean;
	},
): Promise<{ matchCount: number; text: string; truncation: Omit<TruncationResult, "content"> }> {
	if (
		!Number.isSafeInteger(firstPage) ||
		!Number.isSafeInteger(lastPage) ||
		firstPage < 1 ||
		lastPage < firstPage ||
		lastPage > 100_000
	) {
		throw new Error("PDF search page range must be within 1–100000");
	}
	if (!query || query.length > 8192) {
		throw new Error("PDF search query must contain 1–8192 UTF-16 code units");
	}
	if (!path || Buffer.byteLength(path) > 16_384) throw new Error("Invalid PDF search path");
	const maxLines = DEFAULT_MAX_LINES;
	const maxBytes = DEFAULT_MAX_BYTES;
	const output = await runLiteParse(
		{ path, firstPage, lastPage, search: { query, literal, ignoreCase, maxLines, maxBytes } },
		signal,
		true,
	);
	try {
		const { text, matchCount, totalBytes, truncatedBy } = JSON.parse(output);
		if (typeof text !== "string") throw new Error();
		const outputLines = text ? text.split("\n").length : 0;
		const outputBytes = Buffer.byteLength(text);
		if (
			!Number.isSafeInteger(matchCount) ||
			matchCount < outputLines ||
			!Number.isSafeInteger(totalBytes) ||
			totalBytes < outputBytes ||
			outputLines > maxLines ||
			outputBytes > maxBytes ||
			(matchCount === outputLines
				? truncatedBy !== null || totalBytes !== outputBytes
				: truncatedBy !== "bytes" && truncatedBy !== "lines")
		)
			throw new Error();
		return {
			matchCount,
			text,
			truncation: {
				truncated: truncatedBy !== null,
				truncatedBy,
				totalLines: matchCount,
				totalBytes,
				outputLines,
				outputBytes,
				lastLinePartial: false,
				firstLineExceedsLimit: matchCount > 0 && outputLines === 0,
				maxLines,
				maxBytes,
			},
		};
	} catch {
		throw new Error("Invalid PDF search response");
	}
}
