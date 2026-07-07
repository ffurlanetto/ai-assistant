# Plan — Externalize the application name & brand logo

> Goal: (A) make the name "AI Assistant" configurable — at runtime via `config.json` for the UI, and
> via a rename script for the manifest (not modifiable at runtime); (B) integrate a logo
> specific to the project.

## Where "AI Assistant" lives today

- `manifest.json`: `name.short`, `name.full`, `description.short/full`, button tooltip.
- `src/taskpane/taskpane.html`: `<title>AI Assistant</title>`.
- `src/taskpane/components/ChatPanel.tsx:134`: panel header title.

## Technical reality (two scopes)

| Scope | Configurable at runtime? | Mechanism |
|---|---|---|
| **Name in the panel UI** (header, tab title) | ✅ yes | `config.json` (`appName`), read at boot |
| **Name at the Outlook level** (add-in name, ribbon button, store) | ❌ no | Static `manifest.json` → **rename script before build/deployment** |

The manifest is loaded by Outlook, not by our JS: no channel to drive it at runtime
(see the `gap-5` governance plan). Hence the script.

---

## Part A — Application name

Reuses the `OrgPolicy` / `config.json` mechanism from the `gap-5-governance-policy-config` plan.
If that plan isn't implemented yet, this plan introduces a minimal `config.json` limited to `appName`.

### Task A1 — Default + runtime resolution

**Files:** `src/taskpane/config.ts`, `src/taskpane/policy.ts` (or new), `src/taskpane/app-name.ts`, tests.

- [ ] `config.ts`: `export const DEFAULT_APP_NAME = "AI Assistant";`
- [ ] Extend `OrgPolicy` (gap-5) with `appName?: string`; otherwise create `loadAppName(): Promise<string>` that `fetch("/config.json")` → `.appName` with fallback to `DEFAULT_APP_NAME` (any error/absence → default, never a crash).
- [ ] Tests: `config.json` with `appName` → value; absent/invalid → `DEFAULT_APP_NAME`.
- [ ] Commit `feat: externalize app name via config.json (default AI Assistant)`.

### Task A2 — Wire the name into the UI

**Files:** `src/taskpane/components/ChatPanel.tsx`, `src/taskpane/App.tsx` (or `taskpane.tsx`), `src/taskpane/taskpane.html`, tests.

- [ ] Load `appName` at boot (in `App`/`taskpane.tsx`), pass it to `ChatPanel` (prop `appName`); replace the `AI Assistant` literal (`ChatPanel.tsx:134`) with the prop.
- [ ] Set `document.title = appName` at boot (the static HTML `<title>` stays as a fallback).
- [ ] Component test: `ChatPanel` renders the supplied name; default if not supplied.
- [ ] Commit `feat: render configurable app name in task pane header/title`.

### Task A3 — Manifest rename script (build-time)

**Files:** `scripts/rename-addin.sh`, `docs/deployment.md`.

- [ ] `scripts/rename-addin.sh "<New Name>"`: rewrites in `manifest.json` (via `node`/`jq`)
  `name.short`, `name.full`, `description.full`, and the button tooltip; also updates
  `DEFAULT_APP_NAME` (`config.ts`) and, if present, `config.json`. Idempotent, argument
  validation (fail fast if empty), doesn't alter anything else. Example `node`
  implementation:

```bash
#!/usr/bin/env bash
set -euo pipefail
NAME="${1:?usage: rename-addin.sh \"<App Name>\"}"
node - "$NAME" <<'NODE'
const fs = require("fs");
const name = process.argv[2];
const m = JSON.parse(fs.readFileSync("manifest.json", "utf8"));
m.name.short = name.slice(0, 30);
m.name.full = `${name} for Outlook`;
m.description.full = `${name} for Outlook — summarize, draft, sort, and categorize emails.`;
fs.writeFileSync("manifest.json", JSON.stringify(m, null, 2) + "\n");
const cfg = "src/taskpane/config.ts";
fs.writeFileSync(cfg, fs.readFileSync(cfg, "utf8")
  .replace(/DEFAULT_APP_NAME = ".*?"/, `DEFAULT_APP_NAME = "${name}"`));
console.log(`Renamed add-in to "${name}"`);
NODE
```

- [ ] Doc in `docs/deployment.md`: "Renaming the add-in" → `bash scripts/rename-addin.sh "Acme Mail AI"` before `npm run build`.
- [ ] Check: run the script with a test name, `npm run validate`/`tsc` OK, then restore.
- [ ] Commit `chore: add rename-addin.sh for build-time add-in renaming`.

---

## Part B — Logo

A master SVG is **already provided**: `assets/logo.svg` (corporate green tile + envelope + "AI"
spark). It needs to be rendered as PNG at the required sizes and wired in.

> Tooling note: generating binary PNGs requires an SVG rasterizer (`rsvg-convert`,
> `@resvg/resvg-js`, or `sharp`). The script below detects the available tool.

### Task B1 — Icon generation script

**Files:** `scripts/gen-icons.sh`, `package.json` (script `icons`).

- [ ] `scripts/gen-icons.sh`: rasterizes `assets/logo.svg` to `assets/icon-16.png`, `icon-32.png`,
  `icon-64.png`, `icon-80.png`, `icon-128.png`, and `assets/color.png` (128). Detect the rasterizer:

```bash
#!/usr/bin/env bash
set -euo pipefail
SRC=assets/logo.svg
render() { # $1=size $2=out
  if command -v rsvg-convert >/dev/null; then rsvg-convert -w "$1" -h "$1" "$SRC" -o "$2";
  elif command -v magick >/dev/null; then magick -background none "$SRC" -resize "${1}x${1}" "$2";
  else npx --yes @resvg/resvg-js-cli "$SRC" -w "$1" -h "$1" "$2"; fi
}
for s in 16 32 64 80 128; do render "$s" "assets/icon-$s.png"; done
render 128 assets/color.png
echo "icons generated"
```

- [ ] `package.json`: `"icons": "bash scripts/gen-icons.sh"`.
- [ ] Commit `chore: add gen-icons.sh (SVG -> PNG icon sizes)`.

### Task B2 — Monochrome "outline" icon

**Files:** `assets/logo-mono.svg`, `scripts/gen-icons.sh`.

- [ ] `assets/logo-mono.svg`: white silhouette version (envelope + spark) on a
  transparent background, for the manifest's `outline` icon.
- [ ] Extend `gen-icons.sh`: render `assets/outline.png` (128) from `logo-mono.svg`.
- [ ] Commit `chore: monochrome outline icon variant`.

### Task B3 — Regenerate and verify

- [ ] `npm run icons` → regenerates all PNGs. Verify that `manifest.json` correctly references
  `assets/icon-16/32/80.png`, `assets/color.png`, `assets/outline.png` (already the case) — no
  manifest change expected, just updated assets.
- [ ] Visual check: sideload, verify the icon in the ribbon and the add-in card.
- [ ] Commit `feat: apply new project logo across icon assets`.

## Points of attention

- **Full renaming** = manifest script (Part A3) **+** `config.json.appName` for the UI. The two
  cover Outlook and the panel respectively.
- **Brand**: the green is inspired by BNP Paribas (see the `corporate-theme` plan); usage subject to
  internal authorization. The provided logo is generic (envelope + spark), without the official BNP logo.
- **Binary assets**: cannot be generated here without a rasterizer → delivered via `gen-icons.sh` at build time.

## Order

A1 → A2 → A3 (name); B1 → B2 → B3 (logo). Independent parts.
