// Writes the pairs of test drafts and their answer keys. See tests/known-answer/write-drafts.ts.
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { pathToFileURL } from "node:url";
import { build } from "esbuild";

const folder = await mkdtemp(join(tmpdir(), "test-drafts-"));
try {
  const outfile = join(folder, "write-drafts.mjs");
  await build({ entryPoints: ["tests/known-answer/write-drafts.ts"], bundle: true, platform: "node", format: "esm", outfile });
  await import(pathToFileURL(outfile).href);
} finally {
  await rm(folder, { recursive: true, force: true });
}
