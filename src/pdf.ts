import { mkdir, mkdtemp, readdir, rename, rm, stat } from "node:fs/promises";
import { basename, dirname, extname, join, resolve, sep } from "node:path";
import { type TruncationResult, truncateHead } from "@earendil-works/pi-coding-agent";
import { extractLiteParse, screenshotLiteParse, searchLiteParse } from "./liteparse.js";
import { distinct, withFileMutationQueue } from "./output-path.js";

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

function escapeRegex(value: string): string {
	return value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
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

export async function renderPdfPages(
	path: string,
	output: string,
	{ firstPage = 1, lastPage = 100_000 }: PageRange = {},
	options?: { signal?: AbortSignal; source?: string },
): Promise<string[]> {
	if (
		!Number.isSafeInteger(firstPage) ||
		!Number.isSafeInteger(lastPage) ||
		firstPage < 1 ||
		lastPage < firstPage ||
		lastPage > 100_000
	)
		throw new Error("PDF image page range must be within 1–100000");
	const { signal, source = path } = options ?? {};
	if (signal?.aborted) throw new Error("Operation aborted");
	const absolute = resolve(output);
	const asDirectory =
		output.endsWith("/") ||
		output.endsWith(sep) ||
		(await stat(absolute).catch(() => undefined))?.isDirectory();
	const directory = asDirectory ? absolute : dirname(absolute);
	const prefixName = asDirectory
		? basename(source, extname(source))
		: basename(absolute).replace(/\.png$/i, "");
	if (!prefixName) throw new Error("PDF image output needs a nonempty prefix");
	await mkdir(directory, { recursive: true });
	const stage = await mkdtemp(join(directory, ".pi-filler-images-"));
	try {
		const count = await screenshotLiteParse(resolve(path), stage, firstPage, lastPage, signal);
		const files = Array.from({ length: count }, (_, i) =>
			join(directory, `${prefixName}-${firstPage + i}.png`),
		);
		// Use the existing directory as the key so Pi resolves directory symlinks.
		// Different spellings of a family share a queue regardless of prefix files.
		return await withFileMutationQueue(directory, async () => {
			const pattern = new RegExp(`^${escapeRegex(prefixName)}-\\d+\\.png$`);
			const previous = (await readdir(directory, { withFileTypes: true })).filter(({ name }) =>
				pattern.test(name),
			);
			if (previous.some((entry) => entry.isDirectory()))
				throw new Error("A PDF image output path is a directory; use a fresh prefix");
			const stale = previous
				.map(({ name }) => join(directory, name))
				.filter((file) => !files.includes(file));
			const inputs = source === path ? [path] : [source, path];
			for (const file of [...files, ...stale]) await distinct(file, inputs);
			if (signal?.aborted) throw new Error("Operation aborted");
			for (const [i, file] of files.entries())
				await rename(join(stage, `${firstPage + i}.png`), file);
			for (const file of stale) await rm(file, { force: true });
			return files;
		});
	} finally {
		await rm(stage, { recursive: true, force: true });
	}
}
