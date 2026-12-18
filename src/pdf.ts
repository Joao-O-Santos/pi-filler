import { resolve } from "node:path";
import { type TruncationResult, truncateHead } from "@earendil-works/pi-coding-agent";
import { extractLiteParse, searchLiteParse } from "./liteparse.js";

export interface PageRange {
	firstPage?: number;
	lastPage?: number;
}

export interface PdfTextResult {
	text: string;
	truncation: TruncationResult;
	totalPages: number;
	firstPage: number;
	lastPage: number | null;
	continuationPage: number | null;
	pagination: "original";
}

export async function readPdfText(
	path: string,
	range: PageRange = {},
	options?: { signal?: AbortSignal; ocr?: boolean },
): Promise<PdfTextResult> {
	const firstPage = range.firstPage ?? 1;
	const requestedLast = range.lastPage ?? 100_000;
	if (
		!Number.isSafeInteger(firstPage) ||
		!Number.isSafeInteger(requestedLast) ||
		firstPage < 1 ||
		requestedLast < firstPage ||
		requestedLast > 100_000
	) {
		throw new Error("PDF text page range must be within 1–100000");
	}
	const chunks: string[] = [];
	let totalPages = 0;
	let bytes = 0;
	for (let first = firstPage; first <= requestedLast; first += 100) {
		const result = await extractLiteParse(resolve(path), {
			firstPage: first,
			lastPage: Math.min(first + 99, requestedLast),
			ocr: options?.ocr,
			signal: options?.signal,
		});
		if (totalPages && totalPages !== result.totalPages)
			throw new Error("PDF page count changed during extraction");
		totalPages = result.totalPages;
		if (totalPages > 100_000) throw new Error("PDF exceeds 100000 pages");
		for (const page of result.pages) {
			const chunk = `## Physical page ${page.pageNum}\n\n${page.markdown}`;
			bytes += Buffer.byteLength(chunk) + 2;
			if (bytes > 32 * 1024 * 1024)
				throw new Error("PDF text exceeds extraction limit; select a smaller page range");
			chunks.push(chunk);
		}
		if (first + 99 >= totalPages) break;
	}
	const truncation = truncateHead(chunks.join("\n\n"));
	let visibleLength = 0;
	let continuationPage = firstPage;
	for (const [index, chunk] of chunks.entries()) {
		if (visibleLength >= truncation.content.length) break;
		continuationPage = firstPage + index;
		visibleLength += chunk.length + 2;
	}
	return {
		text: truncation.content,
		truncation,
		totalPages,
		firstPage,
		lastPage: firstPage <= totalPages ? Math.min(requestedLast, totalPages) : null,
		continuationPage: truncation.truncated ? continuationPage : null,
		pagination: "original",
	};
}

export function searchPdf(
	path: string,
	query: string,
	options: PageRange & {
		signal?: AbortSignal;
		ignoreCase?: boolean;
		literal?: boolean;
		ocr?: boolean;
	} = {},
) {
	return searchLiteParse(resolve(path), query, options);
}
