# ADR-002: Package the add-in as a multi-stage Docker image (Node build → nginx static serve)

**Date:** 2026-07-07
**Status:** Accepted
**Deciders:** ffurlanetto
**Component(s):** `Dockerfile`, `.dockerignore`, `docker/nginx.conf.template`

---

## Context

The add-in is, and remains, a pure static SPA: `npm run build` produces `dist/` (HTML/JS/CSS),
and B6 requires it be served over HTTPS with `office.js` loaded only from Microsoft's CDN — never
bundled. Deployment so far (docs/deployment.md) assumed a generic static host (Azure Static Web
Apps, Cloudflare Pages, Netlify, S3+CloudFront, …) configured by hand.

We now need a **containerized** path so the add-in can be deployed the same way regardless of
target platform, and specifically to Scaleway Serverless Containers (see ADR-003), which expects
a container image, not a static-host integration.

## Decision

1. **Multi-stage `Dockerfile`**: a `node:22-alpine` build stage runs `npm ci --ignore-scripts &&
   npm run build`; a separate `nginxinc/nginx-unprivileged:1.27-alpine` runtime stage copies only
   `dist/` — no Node, no source, no `node_modules`, no build tooling ships in the final image.
2. **`--ignore-scripts` on `npm ci`**: none of the packages needed to run webpack require a
   postinstall step. This both avoids needing system libraries for `keytar`'s native build (a
   transitive dependency of dev-only CLI tooling never invoked during `npm run build`) and hardens
   the build against a malicious postinstall script in the dependency tree (A5).
3. **Non-root runtime** (`nginx-unprivileged`) rather than the official `nginx` image, and a
   configurable `${PORT}` (default `8080`, IPv4-only — some container runtimes, including
   Scaleway's, don't support binding `[::]` inside the container) via the image's built-in
   `envsubst`-on-templates entrypoint mechanism, rather than hand-rolling one.
4. **CSP tuned for this specific app type**, not a generic lockdown: `frame-ancestors` allowlists
   Outlook's web origins, including `https://*.cloud.microsoft` (Office Add-ins are *meant* to be
   iframed by Outlook — `X-Frame-Options` is omitted because it can't express an allowlist); `connect-src` allows any HTTPS origin because
   the AI base URL is user-configurable to arbitrary OpenAI-compatible endpoints (B7) and the OTLP
   telemetry endpoint is likewise BYO (ADR-006), **plus plaintext HTTP on loopback**
   (`http://localhost:*`, `http://127.0.0.1:*`) — see below; `style-src`
   allows `'unsafe-inline'` because Fluent UI v9 (Griffel) injects runtime `<style>` tags with no
   practical nonce/hash story in a static build; `script-src` allows `'unsafe-inline'` because
   Office.js requires it — see below.

   The `script-src` exception exists for Office.js alone, not for any page we serve (all of ours
   ship zero inline scripts, enforced by `tests/csp.test.ts`). Office.js's bundled MicrosoftAjax
   builds script elements carrying `.text` rather than `src`
   (`Sys._ScriptLoader._createScriptElement`, appended to `<head>`); a strict `script-src` blocks
   them, `Sys.Res` is never populated, and Office.js initialization throws
   `Cannot read properties of undefined (reading 'cannotDeserializeInvalidJson')` from
   `microsoftajax.js` — a stack containing none of our code. Hash-pinning the block was rejected
   because its content is Microsoft's, served from the deliberately unversioned `/lib/1/` CDN path
   (B6), so a change on their side would break production with no prior signal. A nonce plus
   `'strict-dynamic'` was rejected because it voids the host allowlist and requires substituting a
   per-request nonce into the HTML (`sub_filter` on `$request_id`), forcing `taskpane.html` to be
   non-cacheable and adding a deploy-time failure mode to an otherwise plain static server. Note
   that adding a nonce or hash later would *silently* void `'unsafe-inline'` per the CSP spec and
   restore the breakage.

   The containment cost is accepted knowingly: this origin renders untrusted email content, so
   sanitization at the render boundary (`rehype-sanitize` in `MarkdownContent.tsx`) becomes the
   load-bearing XSS defense rather than a second layer behind the CSP.

   The loopback exception is not a general HTTP allowance. It mirrors `isValidBaseUrl`
   (`settings.ts`), which accepts `http://` only for loopback hosts, and it is required by the
   shipped default endpoint (`DEFAULT_BASE_URL = http://localhost:11434/v1`, a local Ollama):
   without it, the out-of-the-box configuration passes the app's own validation and is then blocked
   by the server it is deployed on. Browsers treat loopback as a secure context, so no mixed-content
   rule applies. The port is wildcarded because other local model servers use other ports
   (LM Studio 1234, llama.cpp 8080, vLLM 8000). Marginal risk is ~zero: `https:` is already a
   blanket permit, so script execution already has an unrestricted egress channel — loopback only
   adds reachability to a server on the user's own machine. `[::1]` is accepted by
   `isValidBaseUrl` but omitted from the CSP: the `host-source` grammar does not reliably parse
   IPv6 literals, so the expression risks being silently dropped.
   The `https://*.cloud.microsoft` entry is a wildcard, which the manifest checklist in CLAUDE.md
   B3 tells us to avoid — that rule governs `validDomains`, and the trade-off differs here.
   Microsoft is consolidating its web clients onto that domain and adds subdomains without notice;
   Outlook on the web already frames the task pane from `https://outlook.cloud.microsoft`. An
   enumerated list is what broke the add-in — the browser refuses the frame and the user sees a
   blank pane with nothing in the add-in's own logs, because no add-in code runs at all. Microsoft's
   documented guidance is to add the wildcard and retain the legacy origins during the migration.
   The wildcard covers one Microsoft-controlled domain, not an open framing permit.

5. **Static `/health/live` and `/health/ready`** (A8) both return a bare `200` — there is no
   server-side dependency to probe for a container that only serves static files.

## Rationale

- Keeping the build fully separate from the runtime image is the standard way to avoid shipping
  source, `node_modules`, or build-time secrets in the final artifact.
- `nginx` (vs. a Node static-file server) is a smaller, well-understood, battle-tested option for
  "serve a directory of static files over HTTP" with no additional runtime dependency.
- The CSP deviates from a maximally strict default in four places (`connect-src: https:`,
  `connect-src: http://localhost:*` / `http://127.0.0.1:*`, `style-src: 'unsafe-inline'`,
  `script-src: 'unsafe-inline'`) — all four are inherent to this product's design or its platform
  (BYO AI endpoint, local model servers over loopback, CSS-in-JS UI library, Office.js's own
  inline script injection), not oversights; tightening any of them would break a core feature or
  the add-in outright.

## Alternatives considered

- **Ship Node + `serve`/`http-server` in the runtime image** — rejected: larger image, an extra
  JS runtime attack surface, no benefit over nginx for pure static serving.
- **Distroless / scratch + a static binary web server** — more minimal but adds an unfamiliar
  runtime component to maintain; nginx's template/envsubst and health-check ergonomics outweigh the
  marginal size savings for this project's scale.

## Validation

Verified locally (Docker Hub pulls are blocked in the authoring sandbox by egress policy, so the
build stage was validated outside a container — identical `npm ci --ignore-scripts && npm run
build` — and the nginx template was validated with a real `nginx` binary: `envsubst` substitution,
`nginx -t`, and live requests to `/`, `/taskpane.html`, `/health/live`, `/health/ready`, and a 404
case all passed). The full containerized build is exercised for real on every push by
`docker.yml` (ADR-003), which runs on GitHub-hosted runners with normal registry access.
