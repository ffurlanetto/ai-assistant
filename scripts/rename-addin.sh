#!/usr/bin/env bash
# Renames the add-in at build time: rewrites manifest.json (name, description,
# ribbon group labels, button labels/tooltips) and the DEFAULT_APP_NAME
# build-time default in src/taskpane/config.ts.
#
# manifest.json is loaded by Outlook directly — there is no runtime channel to
# override it (unlike the task pane UI, which reads appName from config.json
# at boot; see src/taskpane/policy.ts and gap-5). A permanent rename therefore
# needs this build-time script, run before `npm run build`.
#
# Usage: scripts/rename-addin.sh "<New App Name>"
#
# Idempotent: re-running with the same name is a no-op; running with a
# different name overwrites the previous one. Does not touch anything else in
# manifest.json (icons, permissions, IDs, URLs, etc.) or config.ts (other
# constants).
set -euo pipefail

NAME="${1:?usage: rename-addin.sh \"<App Name>\"}"

if [[ -z "${NAME// /}" ]]; then
  echo "error: app name must not be blank" >&2
  exit 1
fi

node - "$NAME" <<'NODE'
const fs = require("fs");

const name = process.argv[2];
const manifestPath = "manifest.json";
const manifest = JSON.parse(fs.readFileSync(manifestPath, "utf8"));

const shortName = name.slice(0, 30);
const fullName = `${name} for Outlook`;
const descriptionFull = `${fullName} — summarize, draft, sort, and categorize emails.`;

// Capture the *current* short name before overwriting it: ribbon labels,
// button labels, and tooltips embed it verbatim (e.g. "Open AI Assistant").
// Deriving the search pattern from the live manifest — rather than a
// hardcoded "AI Assistant" literal — keeps repeated renames idempotent
// (renaming twice in a row, or renaming an already-renamed build, both work).
const previousShort = manifest.name.short;
const escapedPrevious = previousShort.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
const previousShortRe = new RegExp(`^${escapedPrevious}$`);
const openPreviousRe = new RegExp(`^Open ${escapedPrevious}$`);
const opensPreviousRe = new RegExp(`^Opens the ${escapedPrevious} chat panel`);

manifest.name.short = shortName;
manifest.name.full = fullName;
manifest.description.full = descriptionFull;

// Ribbon groups/buttons/tooltips: replace the previous name.short wherever it
// appears verbatim, so the rename doesn't miss labels nested under extensions.
function renameOccurrences(node) {
  if (Array.isArray(node)) {
    node.forEach(renameOccurrences);
    return;
  }
  if (node && typeof node === "object") {
    for (const key of Object.keys(node)) {
      const value = node[key];
      if (typeof value === "string") {
        node[key] = value
          .replace(previousShortRe, shortName)
          .replace(openPreviousRe, `Open ${shortName}`)
          .replace(opensPreviousRe, `Opens the ${shortName} chat panel`);
      } else {
        renameOccurrences(value);
      }
    }
  }
}
renameOccurrences(manifest.extensions);

fs.writeFileSync(manifestPath, JSON.stringify(manifest, null, 2) + "\n");

const configPath = "src/taskpane/config.ts";
fs.writeFileSync(
  configPath,
  fs
    .readFileSync(configPath, "utf8")
    .replace(/DEFAULT_APP_NAME = ".*?"/, `DEFAULT_APP_NAME = "${name}"`)
);

const configJsonPath = "config.json";
if (fs.existsSync(configJsonPath)) {
  const cfg = JSON.parse(fs.readFileSync(configJsonPath, "utf8"));
  cfg.appName = name;
  fs.writeFileSync(configJsonPath, JSON.stringify(cfg, null, 2) + "\n");
}

console.log(`Renamed add-in to "${name}"`);
NODE
