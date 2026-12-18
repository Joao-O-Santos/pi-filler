import { open } from "node:fs/promises";

// Reserve exit code 2 for an unavailable parser or native addon. Never forward diagnostics.
let LiteParse;
try {
	({ LiteParse } = await import("@llamaindex/liteparse"));
} catch {
	process.exit(2);
}

// The parent bounds execution and output; never forward parser diagnostics.
try {
	let input = "";
	for await (const chunk of process.stdin) input += chunk;
	const { path, firstPage, lastPage } = JSON.parse(input);
	const file = await open(path, "r");
	let bytes;
	try {
		const limit = 32 * 1024 * 1024;
		const info = await file.stat();
		if (!info.isFile() || info.size > limit) throw new Error();
		bytes = Buffer.alloc(limit + 1);
		let length = 0;
		while (length < bytes.length) {
			const { bytesRead } = await file.read(bytes, length, bytes.length - length, null);
			if (!bytesRead) break;
			length += bytesRead;
		}
		if (length > limit) throw new Error();
		bytes = bytes.subarray(0, length);
		if (bytes.subarray(0, 1024).indexOf("%PDF-") < 0) throw new Error();
	} finally {
		await file.close();
	}
	const parser = new LiteParse({
		ocrEnabled: false,
		quiet: true,
		outputFormat: "markdown",
		targetPages: `${firstPage}-${lastPage}`,
		maxPages: lastPage,
		continueOnPageError: false,
		keepHeadersFooters: true,
	});
	const result = await parser.parse(bytes);
	process.stdout.write(
		JSON.stringify({
			totalPages: result.totalPages,
			pages: result.pages.map(({ pageNum, text, markdown }) => ({ pageNum, text, markdown })),
		}),
	);
} catch {
	process.exitCode = 1;
}
