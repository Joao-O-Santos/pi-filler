import { constants } from "node:fs";
import {
	copyFile,
	lstat,
	mkdir,
	mkdtemp,
	open,
	readFile,
	realpath,
	rename,
	rm,
	stat,
	writeFile,
} from "node:fs/promises";
import { createRequire } from "node:module";
import { tmpdir } from "node:os";
import { basename, delimiter, dirname, extname, isAbsolute, join, resolve } from "node:path";
import { pathToFileURL } from "node:url";
import { PDFDocument } from "@cantoo/pdf-lib";
import { distinct } from "./docx-package.js";
import { MissingExecutableError, type RunCommandOptions, runCommand } from "./process.js";
import { checkGridCraftPrint, MAX_GRIDCRAFT_XLSX_BYTES, prepareXlsxPrint } from "./xlsx-print.js";

interface ExportOptions extends RunCommandOptions {
	backend?: "libreoffice" | "wordcraft" | "gridcraft";
	wordcraftReview?: "clean" | "markup";
}

const MAX_VALIDATED_PDF_BYTES = 128 * 1024 * 1024;
const CLEANUP_WARNING = "Temporary-file cleanup failed; private files may remain.";

// Resolve the existing ancestors without creating output directories on conversion failure.
async function canonicalDirectory(path: string): Promise<string> {
	try {
		return await realpath(path);
	} catch (error) {
		const parent = dirname(path);
		if ((error as NodeJS.ErrnoException).code !== "ENOENT" || parent === path) throw error;
		return join(await canonicalDirectory(parent), basename(path));
	}
}

// Spawn ENOENT can also mean a missing interpreter for a present executable.
async function executableAbsent(
	executable: string,
	cwd: string,
	env: NodeJS.ProcessEnv,
): Promise<boolean> {
	// Only use a search we can verify; Windows spawn also searches system locations.
	if (process.platform === "win32") return false;
	if (!(await stat(cwd)).isDirectory()) return false;
	const dirs = (env.PATH ?? "/usr/bin:/bin").split(delimiter);
	// Relative and empty entries can refer to a different directory before staging.
	// Do not execute from the original directory or infer absence from the probe cwd.
	if (dirs.some((dir) => !isAbsolute(dir))) return false;
	for (const dir of dirs) {
		try {
			// Do not normalize '..': PATH can traverse directory symlinks.
			await lstat(`${dir}/${executable}`);
			return false;
		} catch (error) {
			if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error;
		}
	}
	return true;
}

async function readSizedPdf(path: string, size: number, signal?: AbortSignal): Promise<Buffer> {
	const file = await open(path, constants.O_RDONLY | constants.O_NONBLOCK);
	try {
		const info = await file.stat();
		if (!info.isFile() || info.size !== size) throw new Error();
		// The extra byte detects growth without reading an unbounded file after lstat.
		const bytes = Buffer.allocUnsafe(size + 1);
		let length = 0;
		while (length < bytes.length) {
			signal?.throwIfAborted();
			const { bytesRead } = await file.read(bytes, length, bytes.length - length, length);
			if (!bytesRead) break;
			length += bytesRead;
		}
		if (length !== size) throw new Error();
		return bytes.subarray(0, size);
	} finally {
		await file.close();
	}
}

export async function exportOfficePdf(
	inputPath: string,
	outputPath: string,
	options: ExportOptions = {},
) {
	const input = resolve(inputPath),
		output = resolve(outputPath);
	const extension = extname(input).toLowerCase();
	const backend = options.backend;
	if (backend !== undefined && !["libreoffice", "wordcraft", "gridcraft"].includes(backend))
		throw new Error("export_backend must be libreoffice, wordcraft, or gridcraft");
	let wordcraft = extension === ".docx" && backend !== "libreoffice";
	let gridcraft = extension === ".xlsx" && backend !== "libreoffice";
	let gridcraftFallback = false;
	if (backend === "gridcraft" && extension !== ".xlsx")
		throw new Error("GridCraft PDF export requires XLSX input");
	const review = options.wordcraftReview;
	const reviewRequired = "WordCraft PDF export requires wordcraft_review=clean or markup";
	if (backend === "wordcraft" && extension !== ".docx")
		throw new Error("WordCraft PDF export requires DOCX input");
	if (review !== undefined && !wordcraft)
		throw new Error("wordcraft_review requires DOCX export with default backend or WordCraft");
	if (
		(backend === "wordcraft" || review !== undefined) &&
		review !== "clean" &&
		review !== "markup"
	)
		throw new Error(reviewRequired);
	if (![".docx", ".pptx", ".xlsx"].includes(extension) || extname(output).toLowerCase() !== ".pdf")
		throw new Error("PDF export requires DOCX/PPTX/XLSX input and a .pdf output");
	let temporary: string | undefined;
	let publicationDir: string | undefined;
	let backendVersion = "";
	let pageCount = 0;
	let exportError: Error | undefined;
	let failure = "PDF export requires accessible, distinct input and output paths";
	try {
		if (options.signal?.aborted) throw new Error();
		const source = await realpath(input);
		const outputDir = dirname(output);
		const targetDir = await canonicalDirectory(outputDir);
		const destination = join(targetDir, basename(output));
		await distinct(destination, [input, source]);
		failure = "Could not create PDF export staging directory";
		temporary = await mkdtemp(join(tmpdir(), "pi-filler-export-"));
		const baseOptions = { ...options, cwd: temporary, stdin: undefined };
		let commandOptions = baseOptions;
		if (wordcraft) {
			const env = { ...(options.env ?? process.env) };
			delete env.WORDCRAFT_PASSWORD;
			commandOptions = { ...baseOptions, env, maxBufferBytes: options.maxBufferBytes ?? 64 * 1024 };
			failure = "WordCraft version probe failed or timed out";
			try {
				const version = await runCommand("wordcraft-cli", ["--version"], commandOptions);
				const reported = version.stdout.toString("utf8").trim();
				if (version.code !== 0 || !/^wordcraft-cli \d+\.\d+\.\d+(?:[-+][\w.+-]+)?$/.test(reported))
					throw new Error();
				backendVersion = reported.slice(0, 200);
			} catch (error) {
				if (backend !== undefined || !(error instanceof MissingExecutableError)) throw error;
				if (!(await executableAbsent("wordcraft-cli", temporary, env))) throw new Error();
				if (review !== undefined) {
					failure =
						"WordCraft is unavailable; LibreOffice cannot guarantee the requested wordcraft_review";
					throw new Error();
				}
				wordcraft = false;
				commandOptions = baseOptions;
			}
		}
		if (gridcraft) {
			failure = "GridCraft version probe failed or timed out";
			const env = options.env ?? process.env;
			commandOptions = {
				...baseOptions,
				env,
				maxBufferBytes: options.maxBufferBytes ?? 1024 * 1024,
			};
			try {
				const version = await runCommand("gridcraft-cli", ["--version"], commandOptions);
				const reported = version.stdout.toString("utf8").trim();
				if (
					version.code !== 0 ||
					version.stderr.length !== 0 ||
					!/^gridcraft-cli \d+\.\d+\.\d+(?:[-+][\w.+-]+)?$/.test(reported) ||
					reported.length > 200
				)
					throw new Error();
				backendVersion = reported;
			} catch (error) {
				if (backend !== undefined || !(error instanceof MissingExecutableError)) throw error;
				if (!(await executableAbsent("gridcraft-cli", temporary, env))) throw new Error();
				gridcraft = false;
				gridcraftFallback = true;
				commandOptions = baseOptions;
			}
		}
		const name = wordcraft ? "WordCraft" : gridcraft ? "GridCraft" : "LibreOffice";
		const executable = wordcraft ? "wordcraft-cli" : gridcraft ? "gridcraft-cli" : "libreoffice";
		if (wordcraft) {
			failure = reviewRequired;
			if (review === undefined) throw new Error();
			failure =
				"WordCraft capability probe failed or timed out (requires convert --strict and --markup)";
			const help = await runCommand(executable, ["convert", "--help"], commandOptions);
			const usage = help.stdout.toString("utf8").match(/^\s*wordcraft-cli convert [^\n]*/m)?.[0];
			if (help.code !== 0 || !usage?.includes("[--strict]") || !usage.includes("[--markup]"))
				throw new Error();
		} else if (!gridcraft) {
			failure = "LibreOffice version probe failed or timed out";
			const version = await runCommand(executable, ["--version"], commandOptions);
			const reported = version.stdout.toString("utf8").trim();
			backendVersion =
				extension === ".xlsx"
					? (/^LibreOffice \d+\.\d+\.\d+(?:\.\d+)?(?=\s|$)/.exec(reported)?.[0] ?? "")
					: reported.slice(0, 200);
			if (version.code !== 0 || !backendVersion) throw new Error();
		}

		const staged = join(temporary, `source${extension}`);
		const product = join(temporary, "source.pdf");
		failure = "Could not stage PDF export input";
		const sourceInfo = await stat(source);
		if (!sourceInfo.isFile()) throw new Error();
		let printSheets: Awaited<ReturnType<typeof prepareXlsxPrint>> | undefined;
		if (gridcraft) {
			failure = "GridCraft input exceeds the 128 MiB validation limit";
			if (sourceInfo.size > MAX_GRIDCRAFT_XLSX_BYTES) throw new Error();
			failure =
				"GridCraft refused unsupported or ambiguous XLSX print layout, invalid ZIP data, or exceeded staging limits (including timeout); no fallback";
			printSheets = await prepareXlsxPrint(source, staged, {
				signal: options.signal,
				timeoutMs: options.timeoutMs,
			});
		} else {
			await copyFile(source, staged);
		}
		const args = wordcraft
			? ["convert", staged, product, "--strict", ...(review === "markup" ? ["--markup"] : [])]
			: gridcraft
				? [
						"run",
						"--cmd",
						`file.open=${JSON.stringify({ path: `source${extension}` })}`,
						"--cmd",
						`file.printPreview=${JSON.stringify({ sheets: "all" })}`,
						"--cmd",
						`file.exportPdf=${JSON.stringify({ path: "source.pdf", sheets: "all" })}`,
					]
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
		const limitedPdf = wordcraft || extension === ".xlsx";
		if (limitedPdf && info.size > MAX_VALIDATED_PDF_BYTES) {
			failure = `${name} PDF exceeds the 128 MiB validation limit`;
			throw new Error();
		}
		let plannedPages: number | undefined;
		if (printSheets) {
			failure =
				"GridCraft could not verify the workbook print plan (import warning, missing sheet, unsupported range, page limit, or invalid CLI response); no fallback";
			if (result.stderr.length) throw new Error();
			plannedPages = checkGridCraftPrint(result.stdout.toString("utf8"), printSheets, info.size);
		}
		failure = `${name} did not produce a valid nonempty PDF matching the reported page count`;
		const bytes = limitedPdf
			? await readSizedPdf(product, info.size, options.signal)
			: await readFile(product);
		if (bytes.length !== info.size) throw new Error();
		if (extension === ".xlsx") {
			// pdf-lib can log parser diagnostics even with throwOnInvalidObject enabled.
			// Validate spreadsheet PDFs in a bounded child with both streams captured.
			const module = createRequire(import.meta.url).resolve("@cantoo/pdf-lib");
			const checked = await runCommand(
				process.execPath,
				[
					"--max-old-space-size=256",
					"-e",
					`
const { PDFDocument } = require(process.argv[1]);
const bytes = require('node:fs').readFileSync(0);
PDFDocument.load(bytes, {updateMetadata: false, throwOnInvalidObject: true})
  .then(pdf => process.stdout.write(String(pdf.getPageCount())))
  .catch(() => { process.exitCode = 1; });`,
					module,
				],
				{ ...baseOptions, stdin: bytes, maxBufferBytes: 64 * 1024 },
			);
			const count = checked.stdout.toString("ascii");
			if (checked.code !== 0 || checked.stderr.length || !/^[1-9]\d*$/.test(count))
				throw new Error();
			pageCount = Number(count);
		} else {
			const pdf = await PDFDocument.load(bytes, {
				updateMetadata: false,
				throwOnInvalidObject: true,
			});
			pageCount = pdf.getPageCount();
		}
		if (pageCount < 1 || (plannedPages !== undefined && pageCount !== plannedPages))
			throw new Error();
		options.signal?.throwIfAborted();
		failure = "PDF export output directory changed or became inaccessible";
		if ((await canonicalDirectory(outputDir)) !== targetDir) throw new Error();
		failure = "Could not publish PDF export output";
		await mkdir(targetDir, { recursive: true });
		publicationDir = await mkdtemp(join(targetDir, ".pi-filler-"));
		const sibling = join(publicationDir, "export.pdf");
		await writeFile(sibling, bytes, { mode: 0o600 });
		failure = "PDF export output directory changed or became inaccessible";
		if ((await realpath(outputDir)) !== targetDir) throw new Error();
		failure = "PDF export requires accessible, distinct input and output paths";
		await distinct(destination, [input, source]);
		options.signal?.throwIfAborted();
		failure = "Could not publish PDF export output";
		await rename(sibling, destination);
	} catch (error) {
		// Diagnostics and parser errors can contain document content or local paths.
		exportError = options.signal?.aborted
			? new Error("PDF export aborted")
			: error instanceof MissingExecutableError &&
					(error.executable === "wordcraft-cli" ||
						error.executable === "libreoffice" ||
						(error.executable === "gridcraft-cli" && failure.startsWith("GridCraft version")))
				? error
				: new Error(failure);
	}
	const cleanup = await Promise.allSettled(
		[temporary, publicationDir].flatMap((dir) =>
			dir ? [rm(dir, { recursive: true, force: true })] : [],
		),
	);
	const cleanupFailed = cleanup.some(({ status }) => status === "rejected");
	if (exportError) {
		if (cleanupFailed) throw new Error(`${exportError.message} (${CLEANUP_WARNING})`);
		throw exportError;
	}
	const name = wordcraft ? "WordCraft" : gridcraft ? "GridCraft" : "LibreOffice";
	const warnings = [
		`${name} rendering is not Microsoft Office layout equivalence. Page count does not detect orphaned blocks or overflow; inspect page images.`,
	];
	if (gridcraftFallback)
		warnings.push(
			"GridCraft was not found on PATH; used LibreOffice instead. Its output can differ from GridCraft.",
		);
	if (extension === ".xlsx") {
		warnings.push(
			"The renderer may recalculate formulas; printed results can differ from stored caches or Excel.",
		);
		warnings.push(
			gridcraft
				? "Print planning targets visible worksheets only. Hidden or filtered information can still be disclosed indirectly; this is not sanitization. Review the PDF locally before sharing."
				: "LibreOffice may print hidden content, including hidden sheets with print areas. Review the PDF locally before sharing.",
		);
	}
	if (cleanupFailed) warnings.push(`PDF published. ${CLEANUP_WARNING}`);
	return {
		output,
		pageCount,
		backend: { name, version: backendVersion },
		...(extension === ".xlsx"
			? {
					backendSelection: backend
						? "explicit"
						: gridcraftFallback
							? "missing-gridcraft"
							: "default",
				}
			: {}),
		...(wordcraft ? { wordcraftReview: review } : {}),
		warnings,
	};
}
