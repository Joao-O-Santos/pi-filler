import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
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

export const LITEPARSE_MAX_INPUT_BYTES = 32 * 1024 * 1024;

interface SpatialBox {
	x: number;
	y: number;
	width: number;
	height: number;
}

export interface SpatialWord {
	text: string;
	box?: SpatialBox;
}

async function runLiteParse(
	request: {
		path: string;
		firstPage: number;
		lastPage: number;
		ocr?: boolean;
		search?: object;
		wordBoxes?: boolean;
		images?: string;
	},
	signal?: AbortSignal,
	operation: "extraction" | "search" | "comment anchoring" | "rendering" = "extraction",
) {
	const search = operation === "search";
	const ocr = request.ocr === true;
	if (signal?.aborted) throw new Error("Operation aborted");
	const temporary = ocr
		? await mkdtemp(join(tmpdir(), "pi-filler-ocr-")).catch(() => {
				throw new Error("Could not create temporary PDF OCR directory");
			})
		: undefined;
	const result = await runCommand(
		"node",
		[fileURLToPath(new URL("./liteparse-helper.mjs", import.meta.url))],
		{
			stdin: JSON.stringify({ ...request, temporary }),
			env: temporary
				? {
						...process.env,
						HOME: temporary,
						USERPROFILE: temporary,
						XDG_CACHE_HOME: temporary,
						XDG_CONFIG_HOME: temporary,
						XDG_DATA_HOME: temporary,
						XDG_STATE_HOME: temporary,
						LOCALAPPDATA: temporary,
						APPDATA: temporary,
						TMPDIR: temporary,
						TMP: temporary,
						TEMP: temporary,
					}
				: undefined,
			signal,
			timeoutMs: 30_000,
			// JSON can escape a byte as six bytes. Search returns only bounded excerpts.
			maxBufferBytes: search ? 6 * DEFAULT_MAX_BYTES + 1024 : 10 * 1024 * 1024,
			hideErrorDiagnostics: true,
		},
	)
		.catch((error: unknown) => {
			if (error instanceof Error && error.message === "node timed out after 30000ms") {
				throw new Error(
					search
						? "PDF search timed out after 30 seconds; narrow the page range or simplify the query"
						: operation === "comment anchoring"
							? "PDF comment anchoring timed out after 30 seconds on one page"
							: `PDF ${operation}${operation === "extraction" ? " batch" : ""} timed out after 30 seconds; narrow the page range`,
				);
			}
			throw error;
		})
		.finally(async () => {
			if (temporary) {
				await rm(temporary, { recursive: true, force: true }).catch(() => {
					throw new Error("Could not clean up temporary PDF OCR files");
				});
			}
		});
	if (result.code === 5) throw new Error("PDF input exceeds 32 MiB; use a smaller PDF file");
	if (result.code === 2)
		throw new Error(
			"LiteParse or its native addon is unavailable; reinstall optional dependencies for a supported platform",
		);
	if (search && result.code === 3) throw new Error("Invalid PDF search regular expression");
	if (result.code === 4) throw new Error("PDF exceeds 100000 pages");
	if (result.code === 7) throw new Error("PDF image range starts past the end of the document");
	if (result.code === 8)
		throw new Error(
			"PDF screenshots exceed 20 pages or 64 MiB of PNGs; select fewer pages or use a smaller PDF",
		);
	if (result.code === 6)
		throw new Error(
			"PDF OCR requires a readable, nonempty eng.traineddata file; set TESSDATA_PREFIX to its directory",
		);
	if (result.code !== 0) throw new Error(`PDF ${operation}${ocr ? " with OCR" : ""} failed`);
	return result.stdout.toString("utf8");
}

export async function screenshotLiteParse(
	path: string,
	images: string,
	firstPage: number,
	lastPage: number,
	signal?: AbortSignal,
): Promise<number> {
	const count = Number(
		await runLiteParse({ path, images, firstPage, lastPage }, signal, "rendering"),
	);
	if (!Number.isInteger(count) || count < 1 || count > Math.min(20, lastPage - firstPage + 1))
		throw new Error("Invalid PDF screenshot response");
	return count;
}

/** Internal PDF extraction; page numbers are physical, one-based and inclusive. */
export async function extractLiteParse(
	path: string,
	options: { firstPage: number; lastPage: number; ocr?: boolean; signal?: AbortSignal },
): Promise<LiteParseResult> {
	const { firstPage, lastPage, ocr, signal } = options;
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
	const output = await runLiteParse({ path, firstPage, lastPage, ocr }, signal);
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

/** Native PDF word boxes in top-left viewport coordinates, in extraction order. */
export async function extractLiteParseWords(
	path: string,
	page: number,
	expectedPages: number,
	signal?: AbortSignal,
): Promise<{ width: number; height: number; words: SpatialWord[] }> {
	if (!Number.isSafeInteger(page) || page < 1 || !path || Buffer.byteLength(path) > 16_384) {
		throw new Error("Invalid PDF comment anchoring request");
	}
	const output = await runLiteParse(
		{ path, firstPage: page, lastPage: page, wordBoxes: true },
		signal,
		"comment anchoring",
	);
	try {
		const { totalPages, width, height, words } = JSON.parse(output);
		if (
			totalPages !== expectedPages ||
			!Number.isFinite(width) ||
			!Number.isFinite(height) ||
			width <= 0 ||
			height <= 0 ||
			!Array.isArray(words)
		)
			throw new Error();
		return {
			width,
			height,
			words: words.map(({ text, x, y, width, height }) => {
				if (typeof text !== "string" || !/^\S+$/.test(text)) throw new Error();
				const box =
					[x, y, width, height, x + width, y + height].every(Number.isFinite) &&
					width > 0 &&
					height > 0
						? { x, y, width, height }
						: undefined;
				return { text, box };
			}),
		};
	} catch {
		throw new Error("Invalid PDF comment page geometry or word data");
	}
}

export async function searchLiteParse(
	path: string,
	query: string,
	{
		firstPage = 1,
		lastPage = 100_000,
		ocr,
		signal,
		literal,
		ignoreCase,
	}: {
		firstPage?: number;
		lastPage?: number;
		ocr?: boolean;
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
		{ path, firstPage, lastPage, ocr, search: { query, literal, ignoreCase, maxLines, maxBytes } },
		signal,
		"search",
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
