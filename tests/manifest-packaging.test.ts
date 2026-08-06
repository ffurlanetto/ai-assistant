import { describe, it, expect } from "vitest";
import { existsSync, readFileSync, readdirSync } from "node:fs";
import { resolve } from "node:path";

/**
 * Guards the production packaging of both manifests.
 *
 * `webpack.config.js` rewrites `https://localhost:3000/` to the production host
 * when copying manifests into `dist/`. That rewrite used to cover
 * `manifest*.xml` only, so `manifest.json` — the unified manifest this project
 * distributes (docs/deployment.md, "Which manifest to distribute") — never
 * reached `dist/` and never had its URLs rewritten. An admin following the
 * deploy guide uploaded a manifest whose task pane URL was
 * `https://localhost:3000/taskpane.html`, and Outlook rendered a blank pane.
 *
 * Nothing else catches this: the app builds, the tests pass, and the manifest
 * validates — it just points at a host that doesn't exist for anyone but the
 * developer running `npm run start`.
 */

const ROOT = resolve(__dirname, "..");
const DIST = resolve(ROOT, "dist");

/** Built manifests, or `[]` when `dist/` hasn't been built in this checkout. */
function builtManifests(): string[] {
  if (!existsSync(DIST)) {
    return [];
  }
  return readdirSync(DIST).filter((f) => /^manifest.*\.(xml|json)$/.test(f));
}

describe("manifest packaging", () => {
  it("WebpackCopyPattern_CoversBothManifestFormats_NotJustXml", () => {
    const config = readFileSync(resolve(ROOT, "webpack.config.js"), "utf8");
    const pattern = /from:\s*"(manifest[^"]*)"/.exec(config)?.[1];
    expect(pattern, "no manifest copy pattern found in webpack.config.js").toBeDefined();
    // Must match .json as well as .xml — an xml-only glob is the original bug.
    expect(pattern).toMatch(/json/);
    expect(pattern).toMatch(/xml/);
  });

  it("ManifestJson_ValidDomains_IncludesTheProductionHost", () => {
    const manifest = JSON.parse(readFileSync(resolve(ROOT, "manifest.json"), "utf8"));
    const config = readFileSync(resolve(ROOT, "webpack.config.js"), "utf8");
    const urlProd = /const urlProd = "([^"]+)"/.exec(config)?.[1];
    expect(urlProd, "no urlProd in webpack.config.js").toBeDefined();

    const prodHost = new URL(urlProd!).hostname;
    expect(manifest.validDomains).toContain(prodHost);
  });

  // Only meaningful after `npm run build`; skipped on a clean checkout rather
  // than failing, so `npm run test` works without building first. CI runs the
  // build before the tests, so it is enforced there.
  it("BuiltManifests_ContainNoLocalhostUrls_AfterProductionBuild", () => {
    const manifests = builtManifests();
    if (manifests.length === 0) {
      return;
    }
    for (const name of manifests) {
      const content = readFileSync(resolve(DIST, name), "utf8");
      expect(content, `${name} still points at the dev server`).not.toContain("localhost:3000");
    }
  });

  it("BuiltManifests_IncludeTheUnifiedManifest_AfterProductionBuild", () => {
    const manifests = builtManifests();
    if (manifests.length === 0) {
      return;
    }
    expect(manifests).toContain("manifest.json");
  });
});
