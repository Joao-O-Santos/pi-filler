import { mkdir, mkdtemp, rename, rm, writeFile } from "node:fs/promises";
import { dirname, join } from "node:path";
import { unzipSync, zipSync } from "fflate";

export type OfficePackage = Record<string, Uint8Array>;

export function unpackOfficePackage(bytes: Uint8Array, format: string): OfficePackage {
	try {
		return unzipSync(bytes);
	} catch {
		throw new Error(`Invalid ${format} ZIP package`);
	}
}

export function packOfficePackage(pkg: OfficePackage): Uint8Array {
	return zipSync(pkg);
}

export async function publishPackage(
	pkg: OfficePackage,
	output: string,
	inspect: (path: string) => Promise<unknown>,
): Promise<void> {
	let staging: string | undefined;
	try {
		await mkdir(dirname(output), { recursive: true });
		staging = await mkdtemp(join(dirname(output), ".pi-filler-"));
		const temporary = join(staging, "package");
		await writeFile(temporary, packOfficePackage(pkg), { mode: 0o600 });
		await inspect(temporary);
		await rename(temporary, output);
	} catch (error) {
		const { path, code, syscall } = error as NodeJS.ErrnoException;
		if (path)
			throw Object.assign(new Error(`Could not publish Office package (${code})`), {
				code,
				syscall,
			});
		throw error;
	} finally {
		if (staging)
			await rm(staging, { recursive: true, force: true }).catch(() => {
				throw new Error("Office package staging cleanup failed; private files may remain");
			});
	}
}
