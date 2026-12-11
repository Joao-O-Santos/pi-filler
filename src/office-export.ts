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
import { createRequire } from "node:module";
import { tmpdir } from "node:os";
import { delimiter, dirname, extname, isAbsolute, join, resolve } from "node:path";
import { pathToFileURL } from "node:url";
import { PDFDocument } from "@cantoo/pdf-lib";
import { distinct } from "./docx-package.js";
import { MissingExecutableError, type RunCommandOptions, runCommand } from "./process.js";
import { checkGridCraftPrintAreas } from "./xlsx-print.js";

interface ExportOptions extends RunCommandOptions {
	backend?: "libreoffice" | "wordcraft" | "gridcraft";
	wordcraftReview?: "clean" | "markup";
}

const CLIS = {
	wordcraft: { name: "WordCraft", executable: "wordcraft-cli" },
	gridcraft: { name: "GridCraft", executable: "gridcraft-cli" },
	libreoffice: { name: "LibreOffice", executable: "libreoffice" },
};
const CLEANUP_WARNING = "Temporary-file cleanup failed; private files may remain.";

// ENOENT can also mean a present script has a missing interpreter.
async function executableAbsent(executable: string, cwd: string, env: NodeJS.ProcessEnv) {
	if (process.platform === "win32") return false;
	for (const dir of (env.PATH ?? "/usr/bin:/bin").split(delimiter)) {
		const base = isAbsolute(dir) ? dir : `${cwd}/${dir}`;
		try {
			await lstat(`${base}/${executable}`);
			return false;
		} catch (error) {
			if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error;
		}
	}
	return true;
}

async function rendererVersion(backend: keyof typeof CLIS, options: RunCommandOptions) {
	const { name, executable } = CLIS[backend];
	const result = await runCommand(executable, ["--version"], options);
	// Return only the version token, not build details or subprocess diagnostics.
	const [label, version] = result.stdout.toString("utf8").trim().split(/\s+/);
	if (
		result.code !== 0 ||
		label !== (backend === "libreoffice" ? name : executable) ||
		!/^\d+\.\d+\.\d+(?:\.\d+)?(?:[-+][\w.+-]+)?$/.test(version)
	)
		throw new Error();
	return `${label} ${version}`;
}

async function spreadsheetPdfPages(path: string, options: RunCommandOptions) {
	// pdf-lib can log parser diagnostics even when parsing fails. Keep those
	// streams private for XLSX, without muting logging in the Pi process.
	const result = await runCommand(
		process.execPath,
		[
			"-e",
			`
const { PDFDocument } = require(process.argv[1]);
const bytes = require('node:fs').readFileSync(process.argv[2]);
PDFDocument.load(bytes, {updateMetadata: false, throwOnInvalidObject: true})
  .then(pdf => process.stdout.write(String(pdf.getPageCount())))
  .catch(() => { process.exitCode = 1; });`,
			createRequire(import.meta.url).resolve("@cantoo/pdf-lib"),
			path,
		],
		options,
	);
	const count = result.stdout.toString("ascii");
	if (result.code !== 0 || result.stderr.length || !/^[1-9]\d*$/.test(count)) throw new Error();
	return Number(count);
}

export async function exportOfficePdf(
	inputPath: string,
	outputPath: string,
	options: ExportOptions = {},
) {
	const input = resolve(inputPath),
		output = resolve(outputPath);
	const extension = extname(input).toLowerCase();
	const explicit = options.backend;
	const review = options.wordcraftReview;
	const reviewRequired = "WordCraft PDF export requires wordcraft_review=clean or markup";
	if (![".docx", ".pptx", ".xlsx"].includes(extension) || extname(output).toLowerCase() !== ".pdf")
		throw new Error("PDF export requires DOCX/PPTX/XLSX input and a .pdf output");
	if (explicit !== undefined && !Object.hasOwn(CLIS, explicit))
		throw new Error("export_backend must be libreoffice, wordcraft, or gridcraft");
	if (explicit === "wordcraft" && extension !== ".docx")
		throw new Error("WordCraft PDF export requires DOCX input");
	if (explicit === "gridcraft" && extension !== ".xlsx")
		throw new Error("GridCraft PDF export requires XLSX input");
	let backend =
		explicit ??
		(extension === ".docx" ? "wordcraft" : extension === ".xlsx" ? "gridcraft" : "libreoffice");
	if (review !== undefined && backend !== "wordcraft")
		throw new Error("wordcraft_review requires DOCX export with default backend or WordCraft");
	if (
		(explicit === "wordcraft" || review !== undefined) &&
		review !== "clean" &&
		review !== "markup"
	)
		throw new Error(reviewRequired);

	let staging: string | undefined;
	let publication: string | undefined;
	let backendVersion = "";
	let pageCount = 0;
	let gridcraftFallback = false;
	let exportError: Error | undefined;
	let failure = "PDF export requires accessible, distinct input and output paths";
	try {
		options.signal?.throwIfAborted();
		await distinct(output, [input]);
		failure = "Could not create PDF export staging directory";
		staging = await mkdtemp(join(tmpdir(), "pi-filler-export-"));
		const env = { ...(options.env ?? process.env) };
		delete env.WORDCRAFT_PASSWORD;
		const command = { ...options, cwd: staging, env, stdin: undefined };
		failure = `${CLIS[backend].name} version probe failed or timed out`;
		try {
			backendVersion = await rendererVersion(backend, command);
		} catch (error) {
			if (!(error instanceof MissingExecutableError)) throw error;
			if (!(await executableAbsent(error.executable, staging, env))) throw new Error();
			if (explicit || backend === "libreoffice") throw error;
			if (review !== undefined) {
				failure =
					"WordCraft is unavailable; LibreOffice cannot guarantee the requested wordcraft_review";
				throw new Error();
			}
			gridcraftFallback = backend === "gridcraft";
			backend = "libreoffice";
			failure = "LibreOffice version probe failed or timed out";
			backendVersion = await rendererVersion(backend, command);
		}
		const { name, executable } = CLIS[backend];
		if (backend === "wordcraft" && review === undefined) {
			failure = reviewRequired;
			throw new Error();
		}
		const staged = join(staging, `source${extension}`);
		const product = join(staging, "source.pdf");
		failure = "Could not stage PDF export input";
		await copyFile(input, staged);
		if (backend === "gridcraft") {
			failure =
				"GridCraft could not check XLSX print areas or found an unsupported layout (such as disjoint areas); no fallback";
			await checkGridCraftPrintAreas(staged);
		}
		const args =
			backend === "wordcraft"
				? ["convert", staged, product, "--strict", ...(review === "markup" ? ["--markup"] : [])]
				: backend === "gridcraft"
					? [
							"run",
							"--cmd",
							'file.open={"path":"source.xlsx"}',
							"--cmd",
							'file.exportPdf={"path":"source.pdf","sheets":"all"}',
						]
					: [
							`-env:UserInstallation=${pathToFileURL(join(staging, "profile")).href}`,
							"--headless",
							"--convert-to",
							"pdf",
							"--outdir",
							staging,
							staged,
						];
		failure = `${name} PDF conversion could not run, timed out, or exceeded the diagnostic limit`;
		const result = await runCommand(executable, args, command);
		if (result.code !== 0) {
			failure =
				backend === "wordcraft" && result.code === 3
					? "WordCraft strict PDF export refused an incomplete render (check fonts and pictures)"
					: `${name} PDF conversion failed (exit ${result.code})`;
			throw new Error();
		}
		if (backend === "gridcraft") {
			failure = "GridCraft reported an import warning or an unreadable import result; no fallback";
			const opened = JSON.parse(result.stdout.toString("utf8").split("\n", 1)[0]);
			if (
				opened?.command !== "file.open" ||
				!Array.isArray(opened.result?.warnings) ||
				opened.result.warnings.length
			)
				throw new Error();
		}

		failure = `${name} did not produce a valid nonempty PDF`;
		const info = await stat(product);
		if (!info.isFile()) throw new Error();
		if ((backend === "wordcraft" || extension === ".xlsx") && info.size > 128 * 1024 * 1024) {
			failure = `${name} PDF exceeds the 128 MiB validation limit`;
			throw new Error();
		}
		const bytes = await readFile(product);
		pageCount =
			extension === ".xlsx"
				? await spreadsheetPdfPages(product, command)
				: (
						await PDFDocument.load(bytes, { updateMetadata: false, throwOnInvalidObject: true })
					).getPageCount();
		if (pageCount < 1) throw new Error();
		options.signal?.throwIfAborted();
		failure = "Could not publish PDF export output";
		await mkdir(dirname(output), { recursive: true });
		publication = await mkdtemp(join(dirname(output), ".pi-filler-"));
		const sibling = join(publication, "export.pdf");
		await writeFile(sibling, bytes, { mode: 0o600 });
		options.signal?.throwIfAborted();
		await rename(sibling, output);
	} catch (error) {
		// Diagnostics and parser errors can contain document content or local paths.
		exportError = options.signal?.aborted
			? new Error("PDF export aborted")
			: error instanceof MissingExecutableError
				? error
				: new Error(failure);
	}
	const cleanup = await Promise.allSettled(
		[staging, publication]
			.filter((dir) => dir !== undefined)
			.map((dir) => rm(dir, { recursive: true, force: true })),
	);
	const cleanupFailed = cleanup.some(({ status }) => status === "rejected");
	if (exportError) {
		if (cleanupFailed) throw new Error(`${exportError.message} (${CLEANUP_WARNING})`);
		throw exportError;
	}
	const { name } = CLIS[backend];
	const warnings = [
		`${name} rendering is not Microsoft Office equivalence. Page count does not guarantee content coverage or detect layout problems; review the PDF locally.`,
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
			backend === "gridcraft"
				? "GridCraft targets visible sheets. Hidden or filtered information can still be disclosed indirectly; this is not sanitization."
				: "LibreOffice may print hidden content, including hidden sheets with print areas.",
		);
	}
	if (cleanupFailed) warnings.push(`PDF published. ${CLEANUP_WARNING}`);
	return {
		output,
		pageCount,
		backend: { name, version: backendVersion },
		...(extension === ".xlsx"
			? {
					backendSelection: explicit
						? "explicit"
						: gridcraftFallback
							? "missing-gridcraft"
							: "default",
				}
			: {}),
		...(backend === "wordcraft" ? { wordcraftReview: review } : {}),
		warnings,
	};
}
