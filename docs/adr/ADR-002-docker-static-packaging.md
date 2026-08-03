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
   Outlook's web origins (Office Add-ins are *meant* to be iframed by Outlook — `X-Frame-Options`
   is omitted because it can't express an allowlist); `connect-src` allows any HTTPS origin because
   the AI base URL is user-configurable to arbitrary OpenAI-compatible endpoints (B7) and the OTLP
   telemetry endpoint is likewise BYO (ADR-006), **plus plaintext HTTP on loopback**
   (`http://localhost:*`, `http://127.0.0.1:*`) — see below; `style-src`
   allows `'unsafe-inline'` because Fluent UI v9 (Griffel) injects runtime `<style>` tags with no
   practical nonce/hash story in a static build. `script-src` has no such exception.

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
5. **Static `/health/live` and `/health/ready`** (A8) both return a bare `200` — there is no
   server-side dependency to probe for a container that only serves static files.

## Rationale

- Keeping the build fully separate from the runtime image is the standard way to avoid shipping
  source, `node_modules`, or build-time secrets in the final artifact.
- `nginx` (vs. a Node static-file server) is a smaller, well-understood, battle-tested option for
  "serve a directory of static files over HTTP" with no additional runtime dependency.
- The CSP deviates from a maximally strict default in three places (`connect-src: https:`,
  `connect-src: http://localhost:*` / `http://127.0.0.1:*`, `style-src: 'unsafe-inline'`) — all
  three are inherent to this product's design (BYO AI endpoint, local model servers over loopback,
  CSS-in-JS UI library), not oversights; tightening any of them would break a core feature.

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
