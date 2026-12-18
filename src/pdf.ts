import { mkdir, mkdtemp, readdir, rename, rm, stat } from "node:fs/promises";
import { basename, dirname, extname, join, resolve } from "node:path";
import { type TruncationResult, truncateHead } from "@earendil-works/pi-coding-agent";
import { extractLiteParse } from "./liteparse.js";
import { commandError, type RunCommandOptions, runCommand } from "./process.js";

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

export interface PdfSearchResult {
	matchCount: number;
	text: string;
}

const PDFGREP_MAX_PAGE = 2_147_483_647;

function pageArgs(range: PageRange): string[] {
	const args: string[] = [];
	if (range.firstPage !== undefined) args.push("-f", String(range.firstPage));
	if (range.lastPage !== undefined) args.push("-l", String(range.lastPage));
	return args;
}

function searchPageArgs(range: PageRange): string[] {
	if (range.firstPage === undefined && range.lastPage === undefined) return [];
	const first = range.firstPage ?? 1;
	const last = range.lastPage ?? PDFGREP_MAX_PAGE;
	return ["--page-range", first === last ? String(first) : `${first}-${last}`];
}

function commandOptions(options: RunCommandOptions | undefined, cwd: string): RunCommandOptions {
	return { ...options, cwd: options?.cwd ?? cwd };
}

export async function readPdfText(
	path: string,
	range: PageRange = {},
	options?: RunCommandOptions,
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

function parseSearchOutput(output: string): string[] {
	return output
		.split(/\r?\n/)
		.filter(Boolean)
		.map((line) => {
			const match = line.match(/:(\d+):(.*)$/);
			if (!match) throw new Error(`Unexpected pdfgrep output: ${line}`);
			return `page ${match[1]}: ${match[2] ?? ""}`;
		});
}

export async function searchPdf(
	path: string,
	query: string,
	options: RunCommandOptions & PageRange & { ignoreCase?: boolean; literal?: boolean } = {},
): Promise<PdfSearchResult> {
	const source = resolve(path);
	const args = ["--color", "never", "--with-filename", "--page-number", ...searchPageArgs(options)];
	if (options.ignoreCase) args.push("--ignore-case");
	if (options.literal) args.push("--fixed-strings");
	args.push("--", query, source);
	const result = await runCommand("pdfgrep", args, commandOptions(options, dirname(source)));
	if (result.code !== 0 && result.code !== 1) throw commandError(result, "pdfgrep");
	const matches = parseSearchOutput(result.stdout.toString("utf8"));
	return { matchCount: matches.length, text: matches.join("\n") };
}

async function outputPrefix(output: string, sourcePath: string): Promise<string> {
	const absolute = resolve(output);
	let isDirectory = output.endsWith("/") || output.endsWith("\\");
	try {
		isDirectory = (await stat(absolute)).isDirectory();
	} catch {
		// A not-yet-existing path is treated as a prefix unless it ends in a separator.
	}
	if (isDirectory) {
		await mkdir(absolute, { recursive: true });
		return join(absolute, basename(sourcePath, extname(sourcePath)));
	}
	await mkdir(dirname(absolute), { recursive: true });
	return absolute.replace(/\.png$/i, "");
}

function generatedPage(name: string, prefixName: string): number | undefined {
	if (name === `${prefixName}.png`) return 1;
	const match = name.match(new RegExp(`^${escapeRegex(prefixName)}-(\\d+)\\.png$`));
	return match ? Number(match[1]) : undefined;
}

async function generatedPages(directory: string, prefixName: string): Promise<string[]> {
	return (await readdir(directory))
		.map((name) => ({ name, page: generatedPage(name, prefixName) }))
		.filter((entry): entry is { name: string; page: number } => entry.page !== undefined)
		.sort((a, b) => a.page - b.page)
		.map(({ name }) => name);
}

async function clearGenerated(directory: string, prefixName: string): Promise<void> {
	for (const name of await generatedPages(directory, prefixName)) {
		await rm(join(directory, name), { force: true });
	}
}

export async function renderPdfPages(
	path: string,
	output: string,
	range: PageRange = {},
	options?: RunCommandOptions,
): Promise<string[]> {
	const source = resolve(path);
	const prefix = await outputPrefix(output, source);
	const directory = dirname(prefix);
	const prefixName = basename(prefix);
	const temporaryDirectory = await mkdtemp(join(directory, `.${prefixName}.`));
	const temporaryPrefix = join(temporaryDirectory, prefixName);
	try {
		const result = await runCommand(
			"pdftocairo",
			["-png", ...pageArgs(range), source, temporaryPrefix],
			commandOptions(options, dirname(source)),
		);
		if (result.code !== 0) throw commandError(result, "pdftocairo");

		const names = await generatedPages(temporaryDirectory, prefixName);
		if (names.length === 0) throw new Error("pdftocairo produced no PNG files");
		await clearGenerated(directory, prefixName);
		for (const name of names) {
			await rename(join(temporaryDirectory, name), join(directory, name));
		}
		return names.map((name) => join(directory, name));
	} finally {
		await rm(temporaryDirectory, { recursive: true, force: true });
	}
}
