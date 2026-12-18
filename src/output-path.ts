import { realpath, stat } from "node:fs/promises";
import { resolve } from "node:path";
import { withFileMutationQueue as queueFileMutation } from "@earendil-works/pi-coding-agent";

export async function withFileMutationQueue<T>(
	output: string,
	mutate: () => Promise<T>,
): Promise<T> {
	let started = false;
	try {
		return await queueFileMutation(output, () => {
			started = true;
			return mutate();
		});
	} catch (error) {
		// Pi's queue can fail resolving the key before it calls the operation.
		if (!started) throw new Error("Could not resolve output path for file mutation");
		throw error;
	}
}

async function aliases(input: string, output: string): Promise<boolean> {
	if (input === output) return true;
	try {
		const b = await stat(output, { bigint: true });
		const a = await stat(input, { bigint: true });
		return a.dev === b.dev && a.ino === b.ino;
	} catch (error) {
		if ((error as NodeJS.ErrnoException).code === "ENOENT") return false;
		throw new Error("Could not compare input and output paths");
	}
}

export async function distinct(output: string, inputs: string[]): Promise<void> {
	for (const input of inputs) {
		if (resolve(input) === resolve(output)) throw new Error("Output must differ from every input");
		if (await aliases(input, output)) throw new Error("Output aliases an input");
	}
}

export async function patchOutput(
	input: string,
	output: string,
	overwriteOriginal: boolean,
	kind: string,
): Promise<string> {
	if (!(await aliases(input, output))) return output;
	if (!overwriteOriginal) {
		throw new Error(
			`${kind} output must differ from input (including aliases); set overwrite_original to replace the source`,
		);
	}
	const [source, target] = await Promise.all([realpath(input), realpath(output)]).catch(() => {
		throw new Error("Could not resolve the in-place input and output paths");
	});
	// Atomic replacement updates one directory entry, not every name for a hard link.
	if (source !== target)
		throw new Error(
			"Output aliases an input through a hard link; use the input path to overwrite it",
		);
	return source;
}
