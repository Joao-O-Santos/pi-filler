import { writeSync } from "node:fs";
import { open } from "node:fs/promises";
import { pipeline } from "node:stream/promises";
import { crc32, createInflateRaw } from "node:zlib";
import { Zip, ZipPassThrough } from "fflate";
import { openPromise } from "yauzl";
import { inspectPrintSheets, MAX_GRIDCRAFT_XLSX_BYTES } from "./xlsx-print.js";

const MAX_PARTS = 16_384;
const MAX_METADATA_BYTES = 4 * 1024 * 1024;
const METADATA = new Set([
	"[Content_Types].xml",
	"_rels/.rels",
	"xl/workbook.xml",
	"xl/_rels/workbook.xml.rels",
]);

// Runs only in the staging child. Stream checked member bytes to private disk;
// only the four print metadata parts are retained for XML parsing.
export async function stageXlsxPrint(path: string, renderInput: string) {
	const input = await openPromise(path, { lazyEntries: true, strictFileNames: true });
	try {
		if (input.fileSize > MAX_GRIDCRAFT_XLSX_BYTES || input.entryCount > MAX_PARTS) {
			throw new Error();
		}
		const output = await open(renderInput, "wx", 0o600);
		try {
			const archive = new Zip((error, bytes) => {
				if (error) throw error;
				// The synchronous writes are confined to the child and bound buffering.
				for (let offset = 0; offset < bytes.length; ) {
					const written = writeSync(output.fd, bytes, offset, bytes.length - offset);
					if (!written) throw new Error();
					offset += written;
				}
			});
			const parts = new Map<string, string>();
			const metadata = new Map<string, Uint8Array>();
			let compressed = 0;
			let expanded = 0;
			for await (const entry of input.eachEntry()) {
				const { fileName: name, compressedSize, uncompressedSize, compressionMethod } = entry;
				const lower = name.toLowerCase();
				compressed += compressedSize;
				expanded += uncompressedSize;
				if (
					compressed > MAX_GRIDCRAFT_XLSX_BYTES ||
					expanded > MAX_GRIDCRAFT_XLSX_BYTES ||
					(METADATA.has(name) && uncompressedSize > MAX_METADATA_BYTES) ||
					entry.isEncrypted() ||
					(compressionMethod !== 0 && compressionMethod !== 8) ||
					!name ||
					name.length > 1024 ||
					parts.has(lower) ||
					(name !== "[Content_Types].xml" && /[^\w./-]/.test(name)) ||
					!entry.fileNameRaw.equals(Buffer.from(name)) ||
					name.startsWith("/") ||
					name.split("/").some((part) => part === "." || part === "..") ||
					name.includes("//") ||
					/(?:^|\/)(?:externallinks\/|vbaproject[^/]*|macrosheets\/|_xmlsignatures\/)/.test(
						lower,
					) ||
					name === "__proto__"
				)
					throw new Error();
				parts.set(lower, name);

				const local = await input.readLocalFileHeaderPromise(entry);
				const descriptor = (entry.generalPurposeBitFlag & 8) !== 0;
				// Descriptors and ZIP64 may leave placeholders in the local header.
				if (
					!local.fileName.equals(entry.fileNameRaw) ||
					local.generalPurposeBitFlag !== entry.generalPurposeBitFlag ||
					local.compressionMethod !== compressionMethod ||
					(local.crc32 !== entry.crc32 && !(descriptor && local.crc32 === 0)) ||
					(local.compressedSize !== compressedSize &&
						local.compressedSize !== 0xffffffff &&
						!(descriptor && local.compressedSize === 0)) ||
					(local.uncompressedSize !== uncompressedSize &&
						local.uncompressedSize !== 0xffffffff &&
						!(descriptor && local.uncompressedSize === 0))
				)
					throw new Error();

				const target = new ZipPassThrough(name);
				archive.add(target);
				const data = METADATA.has(name) ? Buffer.allocUnsafe(uncompressedSize) : undefined;
				let size = 0;
				let crc = 0;
				const consume = async (chunks: AsyncIterable<Buffer>) => {
					for await (const chunk of chunks) {
						const next = size + chunk.length;
						if (next > uncompressedSize) throw new Error();
						crc = crc32(chunk, crc);
						if (data) chunk.copy(data, size);
						target.push(chunk);
						size = next;
					}
				};
				const raw = await input.openReadStreamPromise(entry, { decodeFileData: false });
				if (compressionMethod === 8) {
					const inflate = createInflateRaw();
					await pipeline(raw, inflate, consume);
					// Inflate may stop at the end marker without consuming trailing bytes.
					if (inflate.bytesWritten !== compressedSize) throw new Error();
				} else {
					await pipeline(raw, consume);
				}
				if (size !== uncompressedSize || crc !== entry.crc32) throw new Error();
				target.push(new Uint8Array(), true);
				if (data) metadata.set(name, data);
			}
			const sheets = inspectPrintSheets(metadata, parts);
			archive.end();
			return sheets;
		} finally {
			await output.close();
		}
	} finally {
		input.close();
	}
}
