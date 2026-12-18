import { constants } from "node:fs";
import { open } from "node:fs/promises";

let LiteParse;

function parsePages(bytes, firstPage, lastPage, outputFormat, emitWordBoxes = false) {
	return new LiteParse({
		emitWordBoxes,
		ocrEnabled: false,
		quiet: true,
		outputFormat,
		targetPages: `${firstPage}-${lastPage}`,
		maxPages: lastPage,
		continueOnPageError: false,
		keepHeadersFooters: true,
	}).parse(bytes);
}

async function searchPages(bytes, firstPage, lastPage, pattern, { maxLines, maxBytes }) {
	const excerpts = [];
	let matchCount = 0;
	let totalBytes = 0;
	let outputBytes = 0;
	let totalPages;
	let truncatedBy = null;
	for (let first = firstPage; first <= lastPage; first += 100) {
		const last = Math.min(first + 99, lastPage);
		const result = await parsePages(bytes, first, last, "text");
		if (result.totalPages > 100_000) {
			process.exitCode = 4;
			return;
		}
		totalPages ??= result.totalPages;
		if (
			!Number.isSafeInteger(totalPages) ||
			totalPages < 1 ||
			totalPages !== result.totalPages ||
			result.pages.length !== Math.max(0, Math.min(last, totalPages) - first + 1)
		)
			throw new Error();
		for (const [index, { pageNum, text }] of result.pages.entries()) {
			if (pageNum !== first + index || typeof text !== "string") throw new Error();
			if (!text) continue;
			const prefix = `page ${pageNum}: `;
			const lines = text.split(/\r\n|\n|\r/);
			if (lines.at(-1) === "") lines.pop();
			for (const line of lines) {
				if (!pattern.test(line)) continue;
				const lineBytes = prefix.length + Buffer.byteLength(line) + (matchCount ? 1 : 0);
				matchCount++;
				totalBytes += lineBytes;
				// Keep counting after the excerpt budget is exhausted.
				if (truncatedBy) continue;
				if (excerpts.length >= maxLines) truncatedBy = "lines";
				else if (outputBytes + lineBytes > maxBytes) truncatedBy = "bytes";
				else {
					excerpts.push(prefix + line);
					outputBytes += lineBytes;
				}
			}
		}
		if (last >= totalPages) break;
	}
	process.stdout.write(
		JSON.stringify({ text: excerpts.join("\n"), matchCount, totalBytes, truncatedBy }),
	);
}

// The parent bounds execution and output; never forward parser diagnostics.
async function main() {
	let input = "";
	for await (const chunk of process.stdin.setEncoding("utf8")) input += chunk;
	const { path, firstPage, lastPage, search, wordBoxes } = JSON.parse(input);
	// Read stdin before returning a status so it cannot race with a broken input pipe.
	try {
		({ LiteParse } = await import("@llamaindex/liteparse"));
	} catch {
		process.exitCode = 2;
		return;
	}
	let pattern;
	if (search) {
		const { query, literal, ignoreCase } = search;
		try {
			pattern = new RegExp(
				literal ? query.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") : query,
				ignoreCase ? "iu" : "u",
			);
		} catch {
			process.exitCode = 3;
			return;
		}
	}
	const file = await open(path, constants.O_RDONLY | (constants.O_NONBLOCK ?? 0));
	let bytes;
	try {
		const limit = 32 * 1024 * 1024;
		const info = await file.stat();
		if (!info.isFile()) throw new Error();
		if (info.size > limit) {
			process.exitCode = 5;
			return;
		}
		bytes = Buffer.alloc(limit + 1);
		let length = 0;
		while (length < bytes.length) {
			const { bytesRead } = await file.read(bytes, length, bytes.length - length, null);
			if (!bytesRead) break;
			length += bytesRead;
		}
		if (length > limit) {
			process.exitCode = 5;
			return;
		}
		bytes = bytes.subarray(0, length);
		if (bytes.subarray(0, 1024).indexOf("%PDF-") < 0) throw new Error();
	} finally {
		await file.close();
	}
	if (search) {
		await searchPages(bytes, firstPage, lastPage, pattern, search);
		return;
	}
	if (wordBoxes) {
		const { totalPages, pages } = await parsePages(bytes, firstPage, lastPage, "json", true);
		if (pages.length !== 1 || pages[0].pageNum !== firstPage) throw new Error();
		const { width, height, textItems } = pages[0];
		const words = textItems.flatMap((item) => {
			if (item.words?.length) {
				return item.words.map(({ text, x, y, width, height }) => ({ text, x, y, width, height }));
			}
			const tokens = item.text.match(/\S+/g) ?? [];
			if (tokens.length === 1) {
				const { x, y, width, height } = item;
				return [{ text: tokens[0], x, y, width, height }];
			}
			// Keep the tokens for matching, but do not guess their individual positions.
			return tokens.map((text) => ({ text }));
		});
		process.stdout.write(JSON.stringify({ totalPages, width, height, words }));
		return;
	}
	const result = await parsePages(bytes, firstPage, lastPage, "markdown");
	process.stdout.write(
		JSON.stringify({
			totalPages: result.totalPages,
			pages: result.pages.map(({ pageNum, text, markdown }) => ({ pageNum, text, markdown })),
		}),
	);
}

try {
	await main();
} catch {
	process.exitCode = 1;
}
