# Plan — Gap #5: governance — enterprise-managed config

> Goal: let an enterprise **enforce** settings (LLM base URL, token, model) and
> **lock/hide** the corresponding fields in Settings.

## Important technical correction

The **manifest** (unified or add-in-only) **does not offer a standard channel to inject arbitrary
runtime config** into the task pane's JS — there's no "custom properties" element readable by
`Office.js`. So we can't "read from metadata.xml" client-side.

The realistic **admin-driven** mechanism is an **organization config hosted on the same
origin** as the add-in (the enterprise hosts its own bundle):
- **`config.json`** served next to the task pane (`/config.json`), fetched at startup. The admin controls
  this file at deployment time (HTTPS, same origin → no CORS/secret exposed beyond what the add-in
  already receives).
- **Build-time alternative**: constants in `config.ts` (already the `GRAPH_CLIENT_ID` pattern) frozen
  at the enterprise bundle's compile time.

Recommended: **org `config.json`** (editable without rebuild) + fallback to `config.ts`.

## Policy model

```ts
interface OrgPolicy {
  baseUrl?: string;          // enforced if present
  apiKey?: string;           // enforced if present
  model?: string;            // enforced if present
  locked?: ("baseUrl" | "apiKey" | "model")[];  // fields to lock
  hidden?: ("baseUrl" | "apiKey" | "model")[];  // fields to hide in Settings
}
```

Settings resolution: **enforced policy > user override > `config.ts` default**. A `locked`
field is not editable; `hidden` is not displayed (implies `locked`).

> Security note: a token "enforced" client-side remains visible in network requests — it's a
> deployment convenience, not a protected secret. For a real secret, proxy through an enterprise
> backend (out of scope).

## Files

- `src/taskpane/policy.ts` — **new**: `OrgPolicy` type, `loadPolicy(): Promise<OrgPolicy>` (fetch `/config.json`, fallback `{}`), `applyPolicy(settings, policy)`.
- `src/taskpane/settings.ts` — `loadSettings` applies the policy (enforced > user > default).
- `src/taskpane/components/SettingsPanel.tsx` — `locked` fields disabled, `hidden` not rendered; "managed by your organization" banner.
- Associated tests.
- `public/config.json.example` + deployment doc.

---

### Task 1 — Loading the policy

- [ ] `policy.ts`: `loadPolicy()` = `fetch("/config.json")` → parse; any error/absence → `{}` (degrades cleanly, never crashes). `applyPolicy(settings, policy)`: overrides enforced fields.
- [ ] Tests: `config.json` present → enforced values; absent/invalid JSON → `{}` with no error.
- [ ] Commit `feat: load optional org policy from hosted config.json`.

### Task 2 — Settings resolution under policy

- [ ] `settings.ts`: `loadSettings()` (or a `resolveSettings(policy)`) applies **policy > user > default**. Also expose the effective `locked`/`hidden` lists for the UI.
- [ ] Tests: enforced field ignores the user override; non-enforced field keeps the override; default otherwise.
- [ ] Commit `feat: enforce org policy over user settings`.

### Task 3 — Locking/hiding in SettingsPanel

- [ ] `SettingsPanel`: for each field, `disabled` if `locked`, not rendered if `hidden`. `MessageBar` banner "Some settings are managed by your organization" when a policy applies.
- [ ] `handleSave` ignores locked fields (doesn't persist/override them).
- [ ] Component tests: locked field disabled; hidden field absent from the DOM; save doesn't alter an enforced field.
- [ ] Commit `feat: lock/hide policy-managed fields in Settings`.

### Task 4 — Example + deployment doc

- [ ] `public/config.json.example` (baseUrl/model enforced, apiKey/baseUrl hidden). Include in the build (served at the root).
- [ ] "Organization configuration" section in `docs/deployment.md`: how to host `config.json`, locked/hidden effects, client-side token warning.
- [ ] Commit `docs: org policy config.json example and deployment guide`.

## Out of scope

Injection via manifest (unsupported), a truly protected client-side secret (requires a backend
proxy), per-group/per-user policies (`config.json` is per deployment/origin).

## Order

Task 1 → 2 → 3 → 4.
