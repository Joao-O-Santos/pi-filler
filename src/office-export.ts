import {
	copyFile,
	lstat,
	mkdir,
	mkdtemp,
	readFile,
	rename,
	rm,
	stat,
	writeFile,
} from "node:fs/promises";
import { tmpdir } from "node:os";
import { dirname, extname, join, resolve } from "node:path";
import { pathToFileURL } from "node:url";
import { PDFDocument } from "@cantoo/pdf-lib";
import { distinct } from "./docx-package.js";
import { MissingExecutableError, type RunCommandOptions, runCommand } from "./process.js";

interface ExportOptions extends RunCommandOptions {
	backend?: "libreoffice" | "wordcraft";
	wordcraftReview?: "clean" | "markup";
}

const WORDCRAFT_MAX_PDF_BYTES = 128 * 1024 * 1024;

export async function exportOfficePdf(
	inputPath: string,
	outputPath: string,
	options: ExportOptions = {},
) {
	const input = resolve(inputPath),
		output = resolve(outputPath);
	const extension = extname(input).toLowerCase();
	const backend = options.backend === undefined ? "libreoffice" : options.backend;
	if (backend !== "libreoffice" && backend !== "wordcraft")
		throw new Error("export_backend must be libreoffice or wordcraft");
	const wordcraft = backend === "wordcraft";
	const review = options.wordcraftReview;
	if (wordcraft) {
		if (extension !== ".docx") throw new Error("WordCraft PDF export requires DOCX input");
		if (review !== "clean" && review !== "markup")
			throw new Error("WordCraft PDF export requires wordcraft_review=clean or markup");
	} else if (review !== undefined) {
		throw new Error("wordcraft_review requires export_backend=wordcraft");
	}
	if (![".docx", ".pptx", ".xlsx"].includes(extension) || extname(output).toLowerCase() !== ".pdf")
		throw new Error("PDF export requires DOCX/PPTX/XLSX input and a .pdf output");

	const name = wordcraft ? "WordCraft" : "LibreOffice";
	const executable = wordcraft ? "wordcraft-cli" : "libreoffice";
	let temporary: string | undefined;
	let publicationDir: string | undefined;
	let backendVersion: string;
	let pageCount: number;
	let cleanupFailed: boolean;
	let failure = "PDF export requires accessible, distinct input and output paths";
	try {
		if (options.signal?.aborted) throw new Error();
		await distinct(output, [input]);
		failure = "Could not create PDF export staging directory";
		temporary = await mkdtemp(join(tmpdir(), "pi-filler-export-"));
		const env = wordcraft ? { ...(options.env ?? process.env) } : options.env;
		if (wordcraft) delete env?.WORDCRAFT_PASSWORD;
		const commandOptions = {
			...options,
			cwd: temporary,
			env,
			stdin: undefined,
			maxBufferBytes: options.maxBufferBytes ?? (wordcraft ? 64 * 1024 : undefined),
		};
		failure = `${name} version probe failed or timed out`;
		const version = await runCommand(executable, ["--version"], commandOptions);
		backendVersion = version.stdout.toString("utf8").trim().slice(0, 200);
		if (version.code !== 0 || !backendVersion) throw new Error();
		if (wordcraft) {
			if (!/^wordcraft-cli \d+\.\d+\.\d+(?:[-+][\w.+-]+)?$/.test(backendVersion)) throw new Error();
			failure =
				"WordCraft capability probe failed or timed out (requires convert --strict and --markup)";
			const help = await runCommand(executable, ["convert", "--help"], commandOptions);
			const usage = help.stdout.toString("utf8").match(/^\s*wordcraft-cli convert [^\n]*/m)?.[0];
			if (help.code !== 0 || !usage?.includes("[--strict]") || !usage.includes("[--markup]"))
				throw new Error();
		}

		const staged = join(temporary, `source${extension}`);
		const product = join(temporary, "source.pdf");
		failure = "Could not stage PDF export input";
		if (!(await stat(input)).isFile()) throw new Error();
		await copyFile(input, staged);
		const args = wordcraft
			? ["convert", staged, product, "--strict", ...(review === "markup" ? ["--markup"] : [])]
			: [
					`-env:UserInstallation=${pathToFileURL(join(temporary, "profile")).href}`,
					"--headless",
					"--convert-to",
					"pdf",
					"--outdir",
					temporary,
					staged,
				];
		failure = `${name} PDF conversion could not run, timed out, or exceeded the diagnostic limit`;
		const result = await runCommand(executable, args, commandOptions);
		if (result.code !== 0) {
			failure =
				wordcraft && result.code === 3
					? "WordCraft strict PDF export refused an incomplete render (check fonts and pictures)"
					: `${name} PDF conversion failed (exit ${result.code})`;
			throw new Error();
		}

		failure = `${name} did not produce a valid nonempty PDF`;
		const info = await lstat(product);
		if (!info.isFile()) throw new Error();
		if (wordcraft && info.size > WORDCRAFT_MAX_PDF_BYTES) {
			failure = "WordCraft PDF exceeds the 128 MiB validation limit";
			throw new Error();
		}
		const bytes = await readFile(product);
		const pdf = await PDFDocument.load(bytes, {
			updateMetadata: false,
			throwOnInvalidObject: true,
		});
		pageCount = pdf.getPageCount();
		if (pageCount < 1) throw new Error();
		options.signal?.throwIfAborted();
		failure = "Could not publish PDF export output";
		await mkdir(dirname(output), { recursive: true });
		publicationDir = await mkdtemp(join(dirname(output), ".pi-filler-"));
		const sibling = join(publicationDir, "export.pdf");
		await writeFile(sibling, bytes, { mode: 0o600 });
		options.signal?.throwIfAborted();
		await rename(sibling, output);
	} catch (error) {
		if (options.signal?.aborted) throw new Error("PDF export aborted");
		if (error instanceof MissingExecutableError) throw error;
		// Diagnostics and parser errors can contain document content or local paths.
		throw new Error(failure);
	} finally {
		const cleanup = await Promise.allSettled(
			[temporary, publicationDir].flatMap((dir) =>
				dir ? [rm(dir, { recursive: true, force: true })] : [],
			),
		);
		cleanupFailed = cleanup.some(({ status }) => status === "rejected");
	}
	const warnings = [
		`${name} rendering is not Microsoft Office layout equivalence. Page count does not detect orphaned blocks or overflow; inspect page images.`,
	];
	if (cleanupFailed) warnings.push("PDF published, but temporary-file cleanup failed.");
	return {
		output,
		pageCount,
		backend: { name, version: backendVersion },
		...(wordcraft ? { wordcraftReview: review } : {}),
		warnings,
	};
}
