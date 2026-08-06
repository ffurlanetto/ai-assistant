# Release & deployment — ai-assistant

Production deployment guide for the `ai-assistant` Outlook add-in.

> Authentication context: the add-in accesses the mailbox via **Microsoft Graph** with **Nested App Authentication (NAA)**. The legacy EWS/callback-token path is deprecated (see [ADR-001](adr/ADR-001-naa-graph-replaces-ews-callback-tokens.md)). The Entra application ID is hardcoded in `src/taskpane/config.ts` (`GRAPH_CLIENT_ID`) — it is a **public** identifier, not a secret.

---

## Overview

An Office add-in = **static files (HTML/JS/CSS) served over HTTPS** + **a manifest** that points to these files and is distributed to users. Deploying therefore consists of:

1. Producing the production bundle (`npm run build` → `dist/`).
2. Hosting `dist/` behind an **HTTPS** domain.
3. Repointing the manifest **and** the Entra app to this production domain.
4. Distributing the manifest to users.
5. Validating.

```
Code → dist/ (build) → HTTPS hosting → Manifest (prod URLs) → Distribution → Users
                                    ↑
                          Entra app (prod redirect URIs)
```

---

## Prerequisites

- A production **HTTPS domain** (e.g. `https://ai-assistant.contoso.com`).
- Access to the **Entra app** `4d32d9e5-7cec-4606-abf0-6bf660e92fef` (portal [entra.microsoft.com](https://entra.microsoft.com)).
- Depending on the distribution channel:
  - **Internal**: admin rights on the **Microsoft 365 admin center**.
  - **Public**: a **Partner Center** account (Microsoft Marketplace / AppSource).

---

## Renaming the add-in

The name "AI Assistant" lives in two distinct places (see plan
`docs/superpowers/plans/2026-07-02-app-name-and-logo.md`):

| Scope | Configurable at runtime? | Mechanism |
|---|---|---|
| Name in the task pane UI (header, tab title) | ✅ yes | `config.json` (`appName`), read at boot — see the [Organization configuration](#organization-configuration-configjson) section |
| Name at the Outlook level (ribbon, button, add-in card) | ❌ no | Static `manifest.json` → rename script, **before build** |

For a permanent rename (white-labeling, fork), run before `npm run build`:

```bash
bash scripts/rename-addin.sh "Acme Mail AI"
```

The script rewrites in `manifest.json`: `name.short`, `name.full`,
`description.full`, the ribbon group labels, the button labels and tooltips —
and updates `DEFAULT_APP_NAME` in `src/taskpane/config.ts`
(and `config.json` if it already exists at the root). Idempotent: rerunning with the
same name changes nothing; rerunning with a different name cleanly rewrites the
previous name. Then validate with `npx office-addin-manifest validate manifest.json`.

---

## Step 1 — Production build

```bash
npm run build
```

Generates the minified bundle in `dist/`. It is **the content of `dist/`** that gets deployed, never the source code.

---

## Step 2 — HTTPS hosting

Deploy `dist/` on any **HTTPS** static hosting:

- Azure Static Web Apps
- Cloudflare Pages
- Netlify
- AWS S3 + CloudFront
- …

Constraints:

- **HTTPS is mandatory** — Office refuses to load an add-in over HTTP.
- **`office.js` must stay served from the Microsoft CDN** (`https://appsforoffice.microsoft.com/lib/1/hosted/office.js`) — never bundle it (CLAUDE.md B6).
- Define a **CSP** header server-side (see B3). Keep `unsafe-inline` out of every directive you
  can, but note `script-src` **must** allow it: Office.js injects inline scripts of its own
  (ADR-002). Serving the add-in under a stricter `script-src` breaks Office.js initialization.

---

## Step 3 — Repoint the manifest and Entra app to production

### 3a. `manifest.json`

Replace **all** occurrences of `https://localhost:3000/...` with the production domain:

- Source URLs (`sourceLocation`, commands page, task pane).
- Icon URLs.
- `validDomains` — keep the auth domains already present:

```json
"validDomains": ["your-domain.com", "graph.microsoft.com", "login.microsoftonline.com"]
```

### 3b. Entra app — production redirect URIs

Entra portal → the app `4d32d9e5-…` → **Authentication** → **Single-page application**, add (in addition to the localhost URIs):

```
brk-multihub://your-domain.com          ← origin only, no path, brk-multihub:// scheme
https://your-domain.com/taskpane.html
```

- Keep the **multi-tenant** account type.
- `GRAPH_CLIENT_ID` (in the code) **does not change** — it's the same app.
- Required delegated permissions: **`Mail.Read`**, **`User.Read`**.

#### Per-host broker redirects (hosts outside `brk-multihub`)

`brk-multihub://` covers the hosts Microsoft has put in the shared trusted-broker group (Word,
Excel, PowerPoint, Outlook, Teams). A host **outside** that group brokers NAA under its own
scheme, `brk-<host-app-id>://`, and Entra rejects the token request until that exact URI is
registered too:

```
AADSTS700046: Invalid Reply Address. Reply Address must have scheme
brk-<host-app-id>:// and be of Single Page Application type.
```

The fix is to add the scheme the error names, as an **SPA** redirect, alongside — never instead
of — the `brk-multihub` one, with the same origin-only rule:

```
brk-5d661950-3475-41cd-a2c3-d671a3162bc1://your-domain.com    ← Outlook mobile (iOS/Android)
brk-5d661950-3475-41cd-a2c3-d671a3162bc1://localhost:3000     ← same, for `npm run start`
```

The host app id is **taken verbatim from the error message**, not guessed: the trusted-broker
groups are dynamic, so a host covered by `brk-multihub` today may surface its own id tomorrow (and
vice versa). Registering a URI per host you actually support is harmless — extra SPA redirects
have no effect on hosts that don't use them.

> No code change is needed for this. `office-auth.ts` never sets `redirectUri` on the MSAL config,
> which is correct: the host supplies its own broker scheme and the registration only has to
> allow it.

---

## Step 4 — Distribution

### Which manifest to distribute

The repo ships **two** manifests describing the same add-in. They must be kept in sync — a
divergence between them is what once made the add-in appear only in message compose.

| Manifest | Format | Distribute it when |
|---|---|---|
| `manifest.json` | Unified (Teams schema) | M365 admin center → Integrated apps, AppSource, `npm run start`. **Not supported on Outlook for Mac or mobile.** |
| `manifest.xml` | Add-in only (XML) | Outlook classic on Windows, **Outlook for Mac**, Exchange admin center, older tenants |

> **Always distribute the copies from `dist/`, never the repo-root originals.** The repo copies
> point at `https://localhost:3000` — the dev server — and `npm run build` rewrites them to the
> production host on the way into `dist/`. Uploading a repo-root manifest gives every user a blank
> task pane, because the iframe loads a URL that exists only on a developer's machine.
> `tests/manifest-packaging.test.ts` fails the build if a `localhost` URL survives into `dist/`.

Both declare the same set of surfaces:

| Surface | Ribbon context (`manifest.json`) | ExtensionPoint (`manifest.xml`) |
|---|---|---|
| Reading a message | `mailRead` | `MessageReadCommandSurface` |
| Composing a message / reply | `mailCompose` | `MessageComposeCommandSurface` |
| Meeting — organizer | `meetingDetailsOrganizer` | `AppointmentOrganizerCommandSurface` |
| Meeting — attendee | `meetingDetailsAttendee` | `AppointmentAttendeeCommandSurface` |
| No message selected / Reading Pane off | `supportsNoItemContext` | `<SupportsNoItemContext>` |

> **Client caveat.** `supportsNoItemContext` needs **Mailbox 1.13** and works on Outlook **desktop
> only**. On Outlook on the web and new Outlook on Windows, ribbon commands don't appear in the
> read surface at all — the user selects a message and opens the add-in from the message action
> bar. That is expected Microsoft behavior, not a manifest bug.
>
> The requirement gate is set to Mailbox **1.3** (not 1.13) so the ribbon buttons still surface on
> older clients; the 1.13-only features degrade silently there.

> **Any manifest change must be redistributed** — republishing `dist/` is not enough. Bump
> `version` in *both* manifests and re-upload / re-sideload.

### Channels

| Channel | When to use | How |
|---|---|---|
| **M365 admin center → Integrated apps** (Centralized Deployment) | Your organization / internal use | The admin uploads `manifest.json` and assigns it to users/groups |
| **Microsoft Marketplace (AppSource)** via Partner Center | Public / other organizations | Submission for validation: privacy URL, support URL, screenshots required |
| **Sideload** | Testing only | Manual manifest upload |

### Consent (multi-tenant)

Since the app is multi-tenant with the **delegated** permission `Mail.Read`, each user consents **once** on first use. The token only grants access to the signed-in user's **own** mailbox.

Exception: if a tenant has **disabled user consent**, an **admin** of that tenant must grant consent once. You can provide them an admin-consent URL:

```
https://login.microsoftonline.com/organizations/v2.0/adminconsent?client_id=4d32d9e5-7cec-4606-abf0-6bf660e92fef&scope=offline_access openid profile Mail.Read User.Read&redirect_uri=https://your-domain.com/taskpane.html
```

> The `redirect_uri` page must be listed among the app's SPA redirect URIs, alongside the `brk-multihub` one.

---

## Step 5 — Final validation

```bash
npm run validate   # both manifests — must pass
```

> Runs `scripts/validate-manifest.mjs` rather than `office-addin-manifest validate` directly. That
> command validates its own round-tripped object instead of the file, so it reports phantom
> `builtInGroupId` errors on any manifest; the script calls the same schema check on the parsed
> file. The XML manifest still goes to Microsoft's validation gateway as usual. See the script
> header for the full explanation. This step is a **blocking** gate in `quality-gate.yml`.

Test on the target surfaces (CLAUDE.md B6):

- Outlook on the web (Edge/Chrome)
- Outlook (new) / Microsoft 365 on Windows
- Outlook on Mac

Check the access badge in the panel:

- **Full access** → NAA/Graph operational.
- **Not connected** → the client ID resolves but the token fails (consent/redirect).
- **Limited access** → no client ID (EWS fallback).

---

## Organization configuration (`config.json`)

A company can **enforce** the AI provider settings (base URL, API key, model) and
**lock/hide** the corresponding fields in Settings, without rebuilding the bundle.

### How it works

The manifest doesn't offer a standard channel to inject runtime configuration into the task pane's
JS. The chosen mechanism is an **organization config hosted on the same origin** as
the add-in: at startup, the task pane attempts `fetch("/config.json")` (see `src/taskpane/policy.ts`).
Missing file, network error, or invalid JSON → silent fallback to `{}` (no policy), then
to the build-time defaults (`src/taskpane/config.ts`) — never a crash.

### Deploying a policy

1. Copy `public/config.json.example` (included in `dist/` by the build) to `config.json`.
2. Edit the fields to enforce:

```json
{
  "baseUrl": "https://api.your-org.com/v1",
  "model": "gpt-4o-mini",
  "locked": ["baseUrl", "model"],
  "hidden": ["apiKey"]
}
```

3. Deploy this `config.json` **at the root** of the hosting, next to `taskpane.html`.

### `locked` / `hidden` effects

| Field | `locked` | `hidden` |
|---|---|---|
| Behavior | Field shown read-only in Settings; enforced value is kept on save | Field not shown at all (implies `locked`) |
| Resolution | enforced policy > user override (`roamingSettings`) > `config.ts` default | same |

A banner "Some settings are managed by your organization" is shown in Settings as soon as at
least one field is enforced, locked, or hidden.

### Security warning

A token/API key enforced via `config.json` remains **visible client-side** (network requests, DevTools) —
it's a deployment convenience, not a protected secret. For a real secret, proxy the
AI calls through an enterprise backend (out of scope for this feature).

---

## Versioning & rollback

- Increment `version` in `manifest.json` at **every** release.
- Deploying new code = republishing `dist/` on the hosting (the manifest URLs don't change between two code versions on the same domain → no need to redistribute the manifest unless URLs, permissions, or version change).
- **Rollback**: redeploy the previous version's `dist/` on the hosting. If the manifest changed (permissions/URLs), redistribute the old manifest.

---

## Troubleshooting

> If the task pane showed you a code in brackets — e.g. `(NETWORK_UNREACHABLE)` — look it up in
> [error-codes.md](error-codes.md) first. That page covers provider, key, and connectivity
> failures; the table below covers installation, manifest, and hosting ones.

| Symptom | Likely cause | Action |
|---|---|---|
| **Not connected** badge, "The operation attempt is invalid" | `brk-multihub://<domain>` redirect missing, or host without NAA support | Add the SPA redirect; check `Office.context.requirements.isSetSupported("NestedAppAuth","1.1")` |
| `AADSTS700046: Invalid Reply Address … must have scheme brk-<guid>://` | The Outlook host brokering the request is outside the `brk-multihub` group and needs its own per-host redirect | Add `brk-<guid>://<origin>` (guid copied from the error) as an **SPA** redirect, keeping the `brk-multihub` one — see step 3b |
| Consent popup then failure | Tenant without user consent | Provide the admin-consent URL (step 4) |
| **Limited access** badge | `GRAPH_CLIENT_ID` empty in the build | Set `src/taskpane/config.ts` then rebuild |
| `Connecting to 'http://localhost:…' violates … "connect-src 'self' https:"` | Container built before the loopback CSP exception — the AI base URL points at a local model server over plaintext HTTP | Rebuild **and redeploy the image**: the CSP is a response header baked into `docker/nginx.conf.template`, so republishing `dist/` alone does not update it |
| Same CSP error, but the base URL is `http://[::1]:…` | `[::1]` is a valid base URL for the app but is not in the CSP — `host-source` doesn't reliably parse IPv6 literals | Use `http://localhost:…` or `http://127.0.0.1:…` instead |
| `Executing inline script violates … "script-src 'self' https://appsforoffice.microsoft.com"`, followed by `Cannot read properties of undefined (reading 'cannotDeserializeInvalidJson')` in `microsoftajax.js` | Container built before the Office.js inline-script CSP exception. The blocked script is Office.js's own (bundled MicrosoftAjax injects `<script>` elements carrying `.text`), not one of ours — no page we serve has an inline script | Rebuild **and redeploy the image** so `script-src 'unsafe-inline'` (ADR-002) takes effect. As with the loopback exception below, the CSP is a response header in `docker/nginx.conf.template`, so republishing `dist/` alone changes nothing |
| `Refused to load … because it does not appear in the frame-ancestors directive`, blank task pane | Container built before `https://*.cloud.microsoft` was added to `frame-ancestors`. Outlook on the web now frames add-ins from `https://outlook.cloud.microsoft` | Rebuild **and redeploy the image** — the CSP is a response header in `docker/nginx.conf.template`, so republishing `dist/` alone changes nothing. Nothing appears in the add-in's own logs: the frame is refused before any of its code runs |
| Blank task pane, and the manifest's task pane URL is `https://localhost:3000/…` | A manifest taken from the repo root rather than `dist/`. Only the built copies carry production URLs | Distribute `dist/manifest.json` or `dist/manifest.xml`, never the repo-root originals |
| Blank task pane | HTTPS certificate / CSP / wrong manifest URL | Check the HTTPS hosting and the manifest URLs |
| Manifest validation fails on `builtInGroupId` | Ran `office-addin-manifest validate` directly — it validates its own round-tripped object, not the file | Run `npm run validate` instead (see Step 5) |

For fine-grained auth-side diagnostics: enable logs in the task pane console —

```js
localStorage.aiAssistantDebug = "1"
```

then reload and read the `[ai-assistant:adapter]` / `[ai-assistant:auth:*]` lines.

---

## Docker / Scaleway deployment

For the containerized path (Docker image built from the repo's `Dockerfile`,
pushed to Scaleway Container Registry, and deployed to Scaleway Serverless
Containers via GitHub Actions), see
[`docs/deployment-scaleway.md`](deployment-scaleway.md). It's an alternative
to the generic static-hosting steps above, not a replacement for Steps 3–5
(manifest/Entra repointing and validation still apply).

## References

- [ADR-001 — NAA + Graph replaces EWS/callback tokens](adr/ADR-001-naa-graph-replaces-ews-callback-tokens.md)
- [Enable SSO with nested app authentication](https://learn.microsoft.com/office/dev/add-ins/develop/enable-nested-app-authentication-in-your-add-in)
- [Publish an add-in that requires admin consent](https://learn.microsoft.com/office/dev/add-ins/publish/publish-nested-app-auth-add-in)
- [Deploy add-ins in the Microsoft 365 admin center](https://learn.microsoft.com/microsoft-365/admin/manage/manage-deployment-of-add-ins)
- Project commands: CLAUDE.md §B4 · Deployment workflow: §B8
