import { chmod, mkdir, mkdtemp, rename, rm } from "node:fs/promises";
import { dirname, join, resolve } from "node:path";
import { type TruncationResult, truncateHead } from "@earendil-works/pi-coding-agent";
import { inspectDocx } from "./docx.js";
import { distinct } from "./output-path.js";
import { inspectPptx } from "./pptx.js";
import { commandError, type RunCommandOptions, runCommand } from "./process.js";

export type TrackChanges = "accept" | "reject" | "all";

export interface DocxReadOptions extends RunCommandOptions {
	trackChanges?: TrackChanges;
}

export interface DocxTextResult {
	text: string;
	truncation: TruncationResult;
}

export interface DocxSearchResult {
	matchCount: number;
	text: string;
	truncation: TruncationResult;
}

function commandOptions(options: RunCommandOptions | undefined, path: string): RunCommandOptions {
	return { ...options, cwd: options?.cwd ?? dirname(path) };
}

async function runPandoc(
	args: string[],
	options: RunCommandOptions | undefined,
	path: string,
): Promise<Buffer> {
	const result = await runCommand("pandoc", args, commandOptions(options, path));
	if (result.code !== 0) throw commandError(result, "pandoc");
	return result.stdout;
}

async function extractMarkdown(
	path: string,
	from: "docx" | "pptx",
	options?: DocxReadOptions,
): Promise<string> {
	const source = resolve(path);
	const args =
		from === "docx"
			? [
					"--from=docx",
					"--to=markdown-smart",
					`--track-changes=${options?.trackChanges ?? "accept"}`,
				]
			: ["--from=pptx", "--to=gfm"];
	const output = await runPandoc([...args, "--wrap=none", source], options, source);
	return output.toString("utf8");
}

export async function readDocxText(
	path: string,
	options?: DocxReadOptions,
): Promise<DocxTextResult> {
	const truncation = truncateHead(await extractMarkdown(path, "docx", options));
	return { text: truncation.content, truncation };
}

function searchMarkdown(extracted: string, query: string, ignoreCase = false): DocxSearchResult {
	const needle = ignoreCase ? query.toLocaleLowerCase() : query;
	const matches: string[] = [];
	for (const [index, text] of extracted.split(/\r?\n/).entries()) {
		const haystack = ignoreCase ? text.toLocaleLowerCase() : text;
		if (haystack.includes(needle)) matches.push(`line ${index + 1}: ${text}`);
	}
	const truncation = truncateHead(matches.join("\n"));
	return { matchCount: matches.length, text: truncation.content, truncation };
}

export async function searchDocx(
	path: string,
	query: string,
	options: DocxReadOptions & { ignoreCase?: boolean } = {},
): Promise<DocxSearchResult> {
	return searchMarkdown(await extractMarkdown(path, "docx", options), query, options.ignoreCase);
}

export async function readPptxText(
	path: string,
	options?: RunCommandOptions,
): Promise<DocxTextResult> {
	const truncation = truncateHead(await extractMarkdown(path, "pptx", options));
	return { text: truncation.content, truncation };
}

export async function searchPptx(
	path: string,
	query: string,
	options: RunCommandOptions & { ignoreCase?: boolean } = {},
): Promise<DocxSearchResult> {
	return searchMarkdown(await extractMarkdown(path, "pptx", options), query, options.ignoreCase);
}

export interface WriteDocxOptions extends RunCommandOptions {
	referenceDocx?: string;
}

export interface WritePptxOptions extends RunCommandOptions {
	referencePptx?: string;
}

async function writeMarkdown(
	sourcePath: string,
	outputPath: string,
	format: "docx" | "pptx",
	reference: string | undefined,
	options: RunCommandOptions,
): Promise<void> {
	const source = resolve(sourcePath);
	const output = resolve(outputPath);
	if (source === output)
		throw new Error(`${format.toUpperCase()} write output must differ from input`);
	await distinct(output, reference ? [source, resolve(reference)] : [source]);
	let staging: string | undefined;
	try {
		await mkdir(dirname(output), { recursive: true });
		staging = await mkdtemp(join(dirname(output), ".pi-filler-"));
		const temporary = join(staging, `output.${format}`);
		const args = [
			format === "docx" ? "--from=markdown-smart" : "--from=gfm",
			`--to=${format}`,
			"--output",
			temporary,
		];
		if (reference) args.push("--reference-doc", resolve(reference));
		args.push(source);
		const result = await runCommand("pandoc", args, {
			...options,
			cwd: options.cwd ?? dirname(source),
			hideErrorDiagnostics: true,
		});
		if (result.code !== 0) throw commandError(result, "pandoc");
		await (format === "docx" ? inspectDocx(temporary) : inspectPptx(temporary));
		await chmod(temporary, 0o600);
		await rename(temporary, output);
	} catch (error) {
		const { path, code } = error as NodeJS.ErrnoException;
		if (path) throw new Error(`Could not publish Pandoc output (${code})`);
		throw error;
	} finally {
		if (staging)
			await rm(staging, { recursive: true, force: true }).catch(() => {
				throw new Error("Pandoc staging cleanup failed; private files may remain");
			});
	}
}

export async function writeDocx(
	sourcePath: string,
	outputPath: string,
	options: WriteDocxOptions = {},
): Promise<void> {
	return writeMarkdown(sourcePath, outputPath, "docx", options.referenceDocx, options);
}

export async function writePptx(
	sourcePath: string,
	outputPath: string,
	options: WritePptxOptions = {},
): Promise<void> {
	return writeMarkdown(sourcePath, outputPath, "pptx", options.referencePptx, options);
}
