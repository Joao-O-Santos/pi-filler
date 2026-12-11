#!/usr/bin/env node

import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { createReadStream, createWriteStream } from "node:fs";
import { copyFile, mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { pipeline } from "node:stream/promises";

const [tool, destination] = process.argv.slice(2);
if (
	process.platform !== "linux" ||
	process.arch !== "x64" ||
	!destination ||
	(tool !== "wordcraft" && tool !== "gridcraft")
)
	throw new Error(
		"Usage on Linux x64: node scripts/install-latest-craft-cli.mjs wordcraft|gridcraft <cli-path>",
	);

const repo = `storytold/${tool}`;
const metadata = await fetch(`https://api.github.com/repos/${repo}/releases/latest`, {
	signal: AbortSignal.timeout(30_000),
	headers: { Accept: "application/vnd.github+json" },
});
if (!metadata.ok) throw new Error(`${tool} release metadata failed with HTTP ${metadata.status}`);
const release = await metadata.json();
const version = /^v(\d+\.\d+\.\d+)$/.exec(release.tag_name)?.[1];
if (!version || release.draft || release.prerelease)
	throw new Error(`Expected a stable ${tool} release`);
const name = `${tool}-${version}-linux-x86_64.deb`;
const digest = release.assets?.find((asset) => asset.name === name)?.digest;
if (!/^sha256:[a-f0-9]{64}$/.test(digest)) throw new Error(`No SHA-256 digest for ${name}`);

const directory = await mkdtemp(join(tmpdir(), `pi-filler-${tool}-install-`));
try {
	const path = join(directory, name);
	const download = await fetch(`https://github.com/${repo}/releases/download/v${version}/${name}`, {
		signal: AbortSignal.timeout(180_000),
	});
	if (!download.ok) throw new Error(`${tool} download failed with HTTP ${download.status}`);
	await pipeline(download.body, createWriteStream(path));
	const hash = createHash("sha256");
	for await (const chunk of createReadStream(path)) hash.update(chunk);
	if (`sha256:${hash.digest("hex")}` !== digest) throw new Error(`SHA-256 mismatch for ${name}`);

	// Only the headless CLI is needed; do not install the desktop package.
	execFileSync("dpkg-deb", ["--extract", path, directory]);
	await copyFile(join(directory, "usr/bin", `${tool}-cli`), destination);
	console.log(`Installed ${name} CLI (verified ${digest})`);
} finally {
	await rm(directory, { recursive: true, force: true });
}
