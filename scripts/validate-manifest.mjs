// Validates both manifests and exits non-zero on any error, so CI can gate on it.
//
// Why this exists rather than a plain `office-addin-manifest validate manifest.json`:
// that command validates the manifest *after* running it through
// `AppManifestUtils.readTeamsManifest()`, whose generated deserializer
// materializes every optional property as an explicit `undefined` key. The
// schema it then validates against declares `additionalProperties: false`, so
// the tool reports errors for keys it injected itself:
//
//   /extensions/0/ribbons/0/tabs/0/groups/0 must NOT have additional
//   properties. Details: {"additionalProperty":"builtInGroupId"}
//
// The failure is unconditional (it reproduces on a manifest with no ribbon
// customizations of our own) and there is no fixed release — 2.1.6 is latest.
// So we call the same `validateAgainstSchema` the tool calls, but hand it the
// parsed file instead of the round-tripped object. Same schema, same ajv, no
// phantom keys.
//
// The XML manifest has no such problem — it is validated server-side by
// Microsoft's validation gateway — so we just shell out for that one.

import { readFile } from "node:fs/promises";
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { fileURLToPath } from "node:url";
import path from "node:path";

const execFileAsync = promisify(execFile);
const repoRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");

async function validateJsonManifest(file) {
  const { AppManifestUtils } = await import("@microsoft/app-manifest");
  const manifest = JSON.parse(await readFile(file, "utf8"));
  const errors = await AppManifestUtils.validateAgainstSchema(manifest);
  if (errors.length > 0) {
    console.error(`✗ ${path.basename(file)} is not valid:`);
    for (const error of errors) console.error(`  - ${error}`);
    return false;
  }
  console.log(`✓ ${path.basename(file)} is valid`);
  return true;
}

async function validateXmlManifest(file) {
  try {
    await execFileAsync("npx", ["office-addin-manifest", "validate", file], { cwd: repoRoot });
    console.log(`✓ ${path.basename(file)} is valid`);
    return true;
  } catch (error) {
    console.error(`✗ ${path.basename(file)} is not valid:`);
    console.error(error.stdout || error.message);
    return false;
  }
}

const results = [
  await validateJsonManifest(path.join(repoRoot, "manifest.json")),
  await validateXmlManifest(path.join(repoRoot, "manifest.xml")),
];

if (results.includes(false)) process.exit(1);
