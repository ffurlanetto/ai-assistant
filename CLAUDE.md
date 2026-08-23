# CLAUDE.md
<!-- Part A: common kernel — do not modify | Part B: fill in per project — replace all <angle brackets> -->

---

# PART A — COMMON KERNEL

---

## A1 · CORE RULE: PLAN FIRST

**For every request, without exception:**

1. **ANALYZE** the request — impacts, dependencies, regression risks
2. **WRITE** a structured plan (format: `/plan` command) — and, in the same movement, create or
   update the matching ticket in the external tracker, with a reference shared by both so the plan
   and the ticket point at each other (conventions in B8)
3. **WAIT** for explicit approval — accepted: `ok` · `proceed` · `go` · `approved` · `✓`
4. **IMPLEMENT** following the approved plan, step by step
5. **VERIFY**: tests green · lint clean · build OK · zero regressions

> ⛔ No code before the plan is approved.
> ⛔ Any deviation from the approved plan must be flagged and re-approved.

### Context window management

- Run `/compact` after plan approval and before starting implementation
- Run `/compact` when the session exceeds 15 exchanges
- After `/clear`: open the next session with — "Working on `<feature>`, plan approved, current state: `<X>`"

---

## A2 · IMPLEMENTATION PLAN FORMAT

See `.claude/commands/plan.md` — invoked via `/plan`.

---

## A3 · UNIVERSAL DEVELOPMENT STANDARDS

### Non-negotiable principles

- **Separation of concerns**: business logic isolated from handlers / controllers / routes
- **Explicit interfaces / contracts** between components
- **Fail fast**: validate inputs at the boundary, never propagate invalid state
- **Immutability**: prefer immutable structures, avoid hidden side effects
- **Least surprise**: name things by what they actually do, not by intent

### Error handling

- Errors always wrapped with context (`cause: original error`)
- Never silently swallow an error (`catch (e) {}` is forbidden)
- API error messages are generic; detail goes in structured logs
- Distinguish: expected error (business) vs unexpected error (system)

### Logging

- Structured JSON logging — never `print` / `console.log` in production
- Levels: `DEBUG` (dev) · `INFO` (nominal) · `WARN` (degraded) · `ERROR` (action required)
- Never log sensitive data (secrets, PII, tokens)

### Git conventions (Conventional Commits)

Format: `type(scope): short imperative description`
Types: `feat` · `fix` · `docs` · `test` · `refactor` · `chore` · `security` · `perf`
Scope = impacted component/module (defined in Part B). **No commit without green tests or with secrets.**

---

## A4 · TESTS — ABSOLUTE RULES

Test suite must pass before every commit. Commands defined in B4.

| Level | Trigger | Minimum |
|-------|---------|---------|
| **Unit** | Every new public function / method | 80% branches |
| **Integration** | Every cross-component interaction | Nominal + error paths |
| **E2E** | Critical business workflows | Happy path + edge cases |
| **Security** | Every endpoint, every crypto op | Auth, perms, injection |

**Naming:** `[Subject]_[Scenario]_[ExpectedResult]` — e.g. `CreateUser_WithDuplicateEmail_ThrowsConflictError`

**Rules:** one test = one behavior · mocks only at system boundaries · deterministic · no arbitrary `sleep`
· no unmockable clock (inject `now`, never call `new Date()` / `Date.now()` inside the unit under test)
· no unseeded randomness

---

## A5 · SECURITY — SYSTEMATIC CHECKLIST

**Secrets & Credentials**
- [ ] No hardcoded secrets (token, key, password, DSN)
- [ ] Secrets from environment variables or a vault only
- [ ] `.gitignore` covers all local config files

**Validation & Injection**
- [ ] All external inputs validated and sanitized server-side
- [ ] DB queries via ORM or prepared statements — no string concatenation
- [ ] No path traversal possible on file operations

**Authentication & Authorization**
- [ ] Every endpoint checks authentication
- [ ] Permissions verified before any sensitive operation
- [ ] Principle of least privilege applied

**Dependencies**
- [ ] No known critical CVE in added dependencies
- [ ] Versions pinned — no `latest` in production

> **Accepted exception (2026-07-07):** `npm audit` reports 1 high + 11 moderate advisories, all in
> dev-only build/debug tooling (`office-addin-debugging`/`office-addin-dev-settings` → `keytar`/
> `uuid`; `copy-webpack-plugin` → `serialize-javascript`) — none of these ship in `dist/` or are
> imported from `src/` (verified). Fixing them requires breaking major-version bumps to
> `webpack-dev-server` and `copy-webpack-plugin`, out of scope for a no-behavior-change pass.
> `quality-gate.yml` gates on `--audit-level=critical` so a genuinely critical advisory still
> blocks CI; revisit this exception if any of the flagged packages start shipping in the
> production bundle.

**Cryptography** (if applicable)
- [ ] Approved algorithms: SHA-256+, AES-256, RSA-4096, ECDSA P-256+
- [ ] Cryptographic random only — never `Math.random()` for crypto
- [ ] IV/Nonce never reused

---

## A6 · DOCUMENTATION

**ADR**: any architectural change requires an ADR **before** implementation.
Location: `docs/adr/ADR-NNN-short-title.md` — create via `/adr [decision]`

**Code**: every public export has a doc comment · TODO only with ticket ref: `TODO(PROJ-123)` · no commented-out code

---

## A7 · AVAILABLE SLASH COMMANDS

| Command | Description |
|---------|-------------|
| `/plan [request]` | Generate a structured plan — waits for approval |
| `/adr [decision]` | Create a numbered ADR in `docs/adr/` |
| `/review` | Quality + security + performance review of session code |
| `/security-audit [scope]` | Targeted security audit: secrets, crypto, auth, injection |
| `/debug [problem]` | Systematic debugging: reproduce → isolate → fix |
| `/triage-issue [number]` | Turn an external contributor's GitHub issue into the missing plan + linked ticket — never implements |

---

## A8 · OBSERVABILITY

**Tracing**: instrument HTTP entry points, events, and jobs with **OpenTelemetry** · propagate `traceparent` header · never generate trace-id manually · export target defined in B6

**Metrics** (Prometheus format): request latency histogram (P50/P95/P99) · error rate per HTTP code · request volume · business metrics defined in B6

**Health checks**: `GET /health/live` (process alive) · `GET /health/ready` (dependencies reachable) · return `503` if critical dependency unavailable

**Rules**: no trace-id in public API responses · error spans include message + type, not full stack trace · no PII in metric labels

> **Accepted exception (2026-07-23):** this project has no backend (B2), so there is no HTTP entry
> point to instrument and no `/metrics` pull surface to expose — Prometheus-format metrics are not
> produced and none are planned. Observability is OTLP-only (see ADR-006): the OTel Web SDK pushes
> trace spans (agent-loop turns, tool calls, LLM calls) directly from the browser to a **user/org-
> configured, self-hosted-by-default** OTLP-compatible endpoint (e.g. Langfuse), opt-in and off by
> default (`telemetryEnabled`). Latency, error-rate, and volume are derived from that trace data by
> whatever backend the org points at, not from a separate metrics pipeline.

---

## A9 · AI-ASSISTED DEVELOPMENT

- Break any request involving > 200 lines into separate tasks before submitting
- Open each session with: "Working on `<X>`, current state: `<Y>`"
- Use `/debug` for bugs — more effective than free-form descriptions
- A human reads the full diff before every merge, even if `/review` returns PASS
- The approved plan is a contract — any deviation must be flagged and re-approved

**Known limitations**: CLAUDE.md is the shared project memory — keep Part B up to date as the codebase evolves · plans may underestimate system interactions: get an external review for critical tasks · generated tests must be read and understood, not just executed

---

## A10 · PERFORMANCE

- Measure before optimizing — no premature optimization without profiling data
- Define performance budgets in B6 **before** coding (typical: API P99 < 500ms, bundle < 500KB, LCP < 2.5s)
- Any regression detected in `/review` is a blocker

> **Bundle budget (2026-08-03, supersedes the 2026-07-02 and 2026-07-23 exceptions):** this
> project's bundle budget is **< 1 MB**, set in B6, not the generic < 500 KB above. Production
> `taskpane.js` is **729 KiB** — within budget. No exception is outstanding.
>
> The budget was set to 1 MB rather than 500 KB after measuring what the floor actually is: Fluent
> UI v9 + React are ~700 KiB on their own, so 500 KB is unreachable without changing design system.
> It is not a blank cheque — 726 KiB is the post-optimization figure, down from 1139 KiB.
>
> Each candidate was measured by stubbing the package and diffing the emitted bundle (baseline was
> 1139 KiB — the older "~756 KiB" figure in the superseded entry was long out of date):
>
> | Dependency | Cost | Action |
> |---|---:|---|
> | `@azure/msal-browser` | 232 KiB | ✅ split — `office-auth.ts` loads it on the first Graph token request |
> | `react-markdown` + `remark-gfm` + `rehype-sanitize` | 155 KiB | ✅ split — `MarkdownContent.tsx` via `React.lazy`, plain-text fallback |
> | `@opentelemetry/*` | 52 KiB | ✅ split — `telemetry.ts` facade loads `telemetry-otel.ts` only when telemetry is on |
> | `@fluentui/react-icons` | 0 KiB | already tree-shaken — non-issue |
> | Fluent UI core + React | ~700 KiB | **the floor.** Not reducible without dropping the design system |
>
> Result: 1139 → 726 KiB, and the three split chunks (261 / 159 / 55 KiB) are fetched only on the
> paths that need them — a mailbox on the EWS adapter with telemetry off never downloads any of
> them. Initial payload (`taskpane` + `polyfill` + `react`) went 1519 → 1106 KiB.
>
> **Measured and rejected:** raising `tsconfig` `target` from `es5` to `es2019` produces a *larger*
> bundle (1167 KiB) — the downleveling lives in the separate `polyfill` chunk and es5 output
> minifies better. Don't retry this without re-measuring.
>
> ⚠️ The three splits are load-bearing and silently reversible: adding a *static* import of
> `telemetry-otel.ts`, `MarkdownContent.tsx`, or `@azure/msal-browser` anywhere on the initial
> render path makes webpack fold the chunk back into `taskpane.js` with no error and no test
> failure. That exact regression already happened once with OTel (the superseded 2026-07-23 entry
> blamed the webpack config; the real cause was `ai-client.ts` and `agent-loop.ts` importing the
> OTel-laden module statically). `tests/telemetry.test.ts` now guards the OTel one directly.

Performance anti-patterns checklist: see `/review` grid.

---

## A11 · BRANCH, PR & CI WORKFLOW

**Never leave work only on this machine.** Any branch created during a session is pushed as soon as
it carries a commit (`git push -u origin <branch>`). Local-only work is work nobody can review,
resume, or recover.

**Draft PR from the first push.** The first push of a branch opens a **draft** pull request against
its target branch, even when the work is unfinished — the PR is where the diff, the CI result, and
the discussion live, and opening it late hides all three.

**Ready for review, automatically.** The moment the work is done — tests green, lint clean, build OK,
CI green, every acceptance criterion of the approved plan met — the PR is marked ready for review
without waiting to be asked. A draft PR sitting on finished work is a defect to fix, not a normal
resting state.

**CI green is part of "done".** After every push, check the status of the workflow jobs. A red job is
diagnosed and fixed before the task is called finished — never ignored, never left as-is, never
reported as "to be fixed later" without an action. A task whose CI is red is not finished, whatever
the local test run said.

**Merge strategy:** squash merge onto `main` — one reviewed change is one commit in the history.

**Attribution:** a commit generated by an AI assistant carries a `Co-Authored-By:` trailer
(`includeCoAuthoredBy` in `.claude/settings.json`).

---

# PART B — PROJECT CONFIGURATION
<!-- Replace all <angle brackets> with real values. Remove inapplicable lines. -->

---

## B1 · PROJECT IDENTITY

```
Project name  : ai-assistant
Description   : AI-powered Outlook add-in for email summarization, reply drafting, folder sorting, and category labelling via any OpenAI-compatible API
Type          : Office Add-in (Outlook task pane)
Team / Owner  : ffurlanetto
Ticket prefix : AI
```

---

## B2 · TECH STACK

```
Backend   : N/A — no server; AI calls made directly from the add-in
Frontend  : React 18 · Fluent UI v9 (@fluentui/react-components) · Office.js (Outlook)
Mobile    : N/A
Database  : N/A — settings stored in Office.context.roamingSettings
Cache     : N/A
Messaging : N/A
Infra     : Static HTTPS hosting required (Office add-ins must be served over HTTPS) · Dockerized
            (Dockerfile → nginx serving dist/) for containerized hosting on Scaleway Serverless
            Containers, or any generic static HTTPS host (docs/deployment.md)
CI/CD     : GitHub Actions — quality-gate.yml (tests/lint/build/audit/secret-scan on every PR),
            docker.yml (multi-arch build + push to GHCR on every push to main/tag), deploy-scaleway.yml
            (workflow_run-triggered: retags the GHCR image into Scaleway Container Registry and
            redeploys the Serverless Container, gated to vX.Y.Z tags only), release.yml (GitHub
            Release with the dist/ artifact on tag). Mirrors the sibling `hydra` project's
            GHCR-then-retag CI/CD structure — see docs/deployment-scaleway.md.
```

---

## B3 · LANGUAGE / FRAMEWORK-SPECIFIC STANDARDS

Office Add-in (TypeScript / React / Fluent UI) — Outlook task pane.

---

### Code conventions

#### Separation of concerns — mandatory
- **Never call Office.js APIs inside React components** — all `Office.onReady()` gating and mailbox calls go in a dedicated boundary layer (`src/taskpane/office-mail.ts`, `src/taskpane/office-auth.ts`, `src/taskpane/mailbox-adapter.ts`)
- Components receive data and callbacks only — they never import `office-js` directly
- This makes unit testing possible: Office.js is mocked at the boundary, components are tested with React Testing Library

#### Office.js patterns
- Always gate code behind `Office.onReady()` before touching any API
- `context.load()` only the properties you actually read — never load the entire object graph
- Mailbox access goes through the adapter selected in `mailbox-adapter.ts`: Microsoft Graph (via NAA) when a client ID is configured, EWS fallback otherwise — never call `Office.context.mailbox` REST/EWS APIs directly from components
- Batch reads before writes within a single async operation; avoid redundant round-trips to the mailbox

#### Error handling (extends A3)
- Catch `OfficeExtension.Error` separately from generic errors — it carries an `.code` (e.g. `ItemNotFound`, `InvalidArgument`)
- Terminal errors (invalid document state, missing permissions, auth failure): show user-facing message via Fluent UI `MessageBar`, log detail to structured log
- Transient errors (network, sync timeout): retry with exponential backoff
- Never expose internal error messages to the user — map to human-readable strings

```typescript
try {
  await officeMail.getCurrentItemBody();
} catch (error) {
  if (error instanceof OfficeExtension.Error) {
    console.error("Office error:", error.code, error.message, error.debugInfo);
    // show user-friendly message
  }
  throw error;
}
```

#### XSS prevention — critical
- Never use `innerHTML` with user-supplied content — use `innerText` / `textContent`
- If rendering HTML from Office document content, sanitize with `toStaticHTML()` before use
- Use `encodeURIComponent()` on any user-supplied URL values

#### UI / UX
- Use **Fluent UI React v9** (`@fluentui/react-components`) — v8 is legacy, do not introduce it
- Wrap the app root in `<FluentProvider theme={webLightTheme}>` (or dark/high-contrast variants)
- Task pane initial load target: **≤ 500 ms** — defer non-critical initialization
- Operations > 500 ms: show `<Spinner>` — never leave the user without feedback
- For sensitive operations (destructive writes, data publishing): confirm via `Office.context.ui.displayDialogAsync()` — this opens outside the iframe and cannot be obscured by clickjacking

### Tests

- Framework: Vitest + React Testing Library
- **Office.js must be mocked** in unit tests — no real Office runtime in CI
- Mock at the module boundary (`src/taskpane/office-mail.ts`, `office-auth.ts`), not inside components
- Integration / E2E: manual sideloading or `office-addin-debugging` during development
- Test the Office layer separately: inject a fake context, assert calls and state
- Minimum coverage: 80% on the Office boundary modules and custom hooks
- Naming pattern: `[Subject]_[Scenario]_[ExpectedResult]`

```typescript
// vitest.setup.ts — global Office.js mock
vi.stubGlobal("Office", {
  onReady: (cb: (info: unknown) => void) => cb({ host: "Outlook", platform: "PC" }),
  HostType: { Outlook: "Outlook" },
  context: {
    roamingSettings: { get: vi.fn(), set: vi.fn(), saveAsync: vi.fn() },
    mailbox: { item: undefined },
  },
});
```

### Lint & Quality

- ESLint with `@typescript-eslint/recommended` — zero warnings
- Prettier for formatting
- `tsc --noEmit` — zero type errors
- `office-addin-lint` (`npm run lint`)
- `npx office-addin-manifest validate manifest.json` must pass in CI

### Commands (B4)

```bash
# Install
npm install

# Install HTTPS dev certs (once per machine — required by Office)
npx office-addin-dev-certs install

# Dev — sideload in desktop Outlook
npm run start

# Test
npm run test               # Vitest unit tests
npm run test:coverage      # Coverage report

# Lint
npm run lint               # ESLint (office-addin-lint)
npx tsc --noEmit           # Type check

# Validate manifest
npm run validate           # office-addin-manifest validate manifest.json

# Build (production bundle)
npm run build

# Stop / unregister add-in after testing
npm run stop
```

### Typical structure

See B5 for the actual project layout (`src/taskpane/`, `src/commands/`, boundary modules).

### manifest.json (unified manifest)

The project uses the unified Teams-schema manifest (`manifest.json`) rather than the legacy
add-in-only XML manifest format. Key sections actually used: `authorization.permissions.resourceSpecific`
(`Mailbox.ReadWrite.User`), `validDomains` (`localhost`, `graph.microsoft.com`,
`login.microsoftonline.com`), and the `extensions` block wiring the task pane and ribbon command.
See `manifest.json` at the repo root for the current definition, and
[`docs/deployment.md`](../docs/deployment.md) for how its URLs and domains change between
environments.

### index.tsx baseline

```typescript
import React from "react";
import { createRoot } from "react-dom/client";
import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import App from "./App";

Office.onReady(() => {
  const container = document.getElementById("root");
  if (!container) throw new Error("Root element not found");
  createRoot(container).render(
    <FluentProvider theme={webLightTheme}>
      <App />
    </FluentProvider>
  );
});
```

### .tool-versions (asdf)

```
nodejs 22.11.0
```

```bash
asdf plugin add nodejs && asdf install
```

### Security checklist (Office add-in supplement to A5)

**Manifest**
- [ ] Unique GUID (`id` in `manifest.json`) — not a placeholder
- [ ] `authorization.permissions` set to minimum needed (`Mailbox.ReadWrite.User` is required for
      read + categorize + folder move; do not widen without a documented reason)
- [ ] `validDomains` lists only domains actually used — no wildcards
- [ ] All source URLs use HTTPS — no HTTP
- [ ] `npm run validate` (`office-addin-manifest validate manifest.json`) passes in CI

**Client-side security**
- [ ] No secrets, API keys, or credentials in any JS/TS file — proxy via backend
- [ ] No `innerHTML` with unsanitized input — use `innerText` or `toStaticHTML()`
- [ ] Sensitive operations confirmed via `Office.context.ui.displayDialogAsync()` (outside the iframe)
- [ ] CSP header set on your hosted server — no `unsafe-inline` if avoidable

> **Accepted exception (2026-08-03) — `script-src 'unsafe-inline'`:** it is *not* avoidable here.
> Office.js's bundled MicrosoftAjax injects script elements carrying `.text` rather than `src`
> (`Sys._ScriptLoader._createScriptElement`). A strict `script-src` blocks them and Office.js
> initialization dies with `Cannot read properties of undefined (reading
> 'cannotDeserializeInvalidJson')` from `microsoftajax.js` — a stack with none of our code in it.
> Rationale and the rejected alternatives (hash-pinning, nonce + `'strict-dynamic'`) are in
> ADR-002 and in the comment above the `add_header` line in `docker/nginx.conf.template`.
>
> The exception is for Office.js only: every script **we** ship stays external, and
> `tests/csp.test.ts` fails the build if an inline `<script>` appears in any of our HTML
> templates. It also guards the directive in both directions — tightening `script-src` back, or
> adding a nonce/hash (which per the CSP spec silently voids `'unsafe-inline'`), fails CI.
>
> Consequence to keep in mind when reviewing render code: this origin displays untrusted email
> content, so `rehype-sanitize` in `MarkdownContent.tsx` is now the load-bearing XSS defense
> rather than a second layer behind the CSP. Treat any new HTML sink as security-critical.
- [ ] `Office.context.document.settings` not used for PII — stored server-side only

**Cross-platform**
- [ ] Tested on Office on the web (Chrome/Edge/Safari)
- [ ] Tested on Office for Windows (Microsoft 365)
- [ ] Tested on Office for Mac
- [ ] `npx office-addin-debugging stop` run after every test session

**Marketplace (if applicable)**
- [ ] Privacy statement URL declared in manifest
- [ ] Add-in functional when no document is open (graceful degradation)
- [ ] Icon assets provided in all required sizes (16, 32, 64, 80 px)


---

## B4 · DEVELOPMENT COMMANDS

```bash
npm install                                          # install dependencies
npx office-addin-dev-certs install                   # once per machine — install HTTPS dev certs
npm run start                                        # dev — sideload in desktop Outlook
npm run test                                         # Vitest unit tests (required before every commit)
npm run test:coverage                                # unit tests with branch coverage report (≥80% on boundary modules)
npm run lint                                         # ESLint — zero warnings allowed
npx tsc --noEmit                                     # TypeScript type check — zero errors
npm run validate                                     # validate manifest.json
npm run build                                        # production bundle to dist/
npm run stop                                         # unregister add-in after testing

docker build -t ai-assistant .                       # build the container image (nginx + dist/)
docker run --rm -p 8080:8080 ai-assistant            # run it locally — http://localhost:8080/taskpane.html
```

---

## B5 · PROJECT ARCHITECTURE

> The original tab-based UI (`TabBar` + one tab per feature) was replaced by a single
> chat-first `ChatPanel` driving a tool-calling agent loop — see
> `docs/superpowers/plans/2026-06-30-chat-assistant-redesign.md`.

```
ai-assistant/
├── CLAUDE.md
├── docs/
│   ├── adr/
│   ├── specs/
│   └── superpowers/
│       ├── plans/
│       └── specs/
├── src/
│   ├── taskpane/
│   │   ├── taskpane.html            HTML shell (Office.js script tag)
│   │   ├── index.tsx                Entry point — Office.onReady gate, mounts App
│   │   ├── App.tsx                  Root — FluentProvider/theme + Settings toggle + org policy load
│   │   ├── ai-client.ts             OpenAI-compatible fetch wrapper (boundary module) — sendChat/sendChatStream
│   │   ├── agent-loop.ts            Tool-calling orchestration loop driving the chat (runAgentLoop)
│   │   ├── mailbox-adapter.ts       MailboxAdapter interface + GraphAdapter/OfficeJsAdapter + detectAdapter (boundary module)
│   │   ├── office-mail.ts           Office.js calls scoped to the open item — body, attachments, insert reply (boundary module)
│   │   ├── office-auth.ts           NAA/Graph token acquisition (boundary module)
│   │   ├── settings.ts              roamingSettings R/W + AddinSettings/StyleProfile types
│   │   ├── policy.ts                Org policy resolution (imposed/locked/hidden settings fields)
│   │   ├── config.ts                Build-time defaults (Graph client ID, default AI provider)
│   │   ├── conversation-types.ts    DisplayMessage type shared by ChatPanel and history.ts
│   │   ├── history.ts               Persisted conversation list (roamingSettings, `ConversationRecord`)
│   │   ├── dashboard.ts             Mailbox overview aggregation (unread, needs-reply, meetings, categories)
│   │   ├── insights.ts              Per-email urgency/suggested-action classification
│   │   ├── use-email-insight.ts     React hook wrapping insights.ts + the classification gate for the open item
│   │   ├── data-classification.ts   AI-egress gate (ADR-005) — Purview sensitivity label + content heuristic
│   │   ├── suggestions.ts           Folder/tag suggestion generation
│   │   ├── triage-rules.ts          CRUD for user-defined triage rules (roamingSettings)
│   │   ├── triage.ts                Rule-based email classification + apply (move/categorize)
│   │   ├── tasks.ts                 Follow-up task list types + helpers
│   │   ├── error-codes.ts           Registry of user-facing error codes — kept in step with docs/error-codes.md by a test
│   │   ├── json-extract.ts          stripCodeFence — strips a Markdown fence from a raw LLM response
│   │   ├── debug.ts                 Opt-in console logger gated by a localStorage flag
│   │   ├── telemetry.ts             Opt-in OTLP tracing facade (boundary module, ADR-006) — no OTel imports
│   │   ├── telemetry-otel.ts        OTel Web SDK impl behind that facade — lazily imported, never statically
│   │   ├── theme.ts                 Fluent UI brand theme (BNP Paribas green)
│   │   └── components/
│   │       ├── ChatPanel.tsx            Main surface — message list, input, history/dashboard/tasks/rules/settings nav
│   │       ├── ChatMessage.tsx          One chat bubble — lazy Markdown + plain-text fallback, optional "Insert into email"
│   │       ├── MarkdownContent.tsx      Sanitized Markdown renderer — code-split, loaded on the first assistant answer
│   │       ├── Citations.tsx            "Sources" list of emails read by the agent loop for an answer
│   │       ├── QuickActions.tsx         Icon row (summarize/draft/folder/tag) above the chat input
│   │       ├── FolderSuggestButton.tsx  Folder-move suggestion menu (Graph-only)
│   │       ├── TagSuggestButton.tsx     Category suggestion popover + apply (Graph-only)
│   │       ├── EmailInsightBanner.tsx   Urgency/suggested-action banner for the open email
│   │       ├── DashboardPanel.tsx       Mailbox overview panel (unread/needs-reply/meetings/categories + AI summary)
│   │       ├── HistoryPanel.tsx         Past conversations list — resume/delete/new
│   │       ├── TasksPanel.tsx           Follow-up task list — add/toggle/edit/delete
│   │       ├── RulesPanel.tsx           Triage rules editor + run-triage trigger
│   │       ├── StyleProfileEditor.tsx   Writing-style profile form (tone/length/greeting/etc.)
│   │       └── SettingsPanel.tsx        AI model / mailbox / writing style / advanced settings tabs
│   └── commands/
│       ├── commands.html            Ribbon command function file host
│       └── commands.ts              Ribbon function commands (no task pane)
├── tests/
│   ├── vitest.setup.ts              Global Office.js mocks
│   ├── *.test.ts                    One suite per src/taskpane/*.ts boundary/domain module
│   └── components/
│       └── *.test.tsx               One suite per src/taskpane/components/*.tsx component
├── manifest.json                    Outlook add-in manifest (unified schema)
└── webpack.config.js                Dev (hot reload) + Prod (minified)
```

| Component | Responsibility |
|-----------|---------------|
| `ai-client.ts` | POST to OpenAI-compatible `/chat/completions` (streaming + non-streaming) — reads config from settings. `AiError` carries an `ErrorCode` that is both shown to the user and used as the telemetry `errorClass` |
| `error-codes.ts` | The `ErrorCode` union + summaries. Every code must have a row in `docs/error-codes.md` and vice versa (`tests/error-codes.test.ts`). Codes are a compatibility surface: they get screenshotted into bug reports and grouped on in telemetry dashboards |
| `agent-loop.ts` | Multi-turn tool-calling loop: sends chat + tool defs, executes requested tools via the mailbox adapter, repeats until a plain-text reply |
| `mailbox-adapter.ts` | Mailbox access abstraction — `GraphAdapter` (Microsoft Graph via NAA) or `OfficeJsAdapter` (EWS fallback), selected by `detectAdapter()` |
| `office-mail.ts` | Office.js calls scoped to the currently open item — read body/attachments, insert reply |
| `office-auth.ts` | Acquires delegated Graph tokens via Nested App Authentication |
| `settings.ts` | Load/save `AddinSettings` + `StyleProfile` via `roamingSettings` |
| `policy.ts` | Resolves org-imposed settings (locked/hidden fields) on top of user + build-time defaults |
| `data-classification.ts` | Gates AI egress on Purview sensitivity label / content heuristic (ADR-005) |
| `telemetry.ts` | Opt-in OTLP trace export facade (ADR-006) — span helpers accept only structural fields, never email/AI content; holds no `@opentelemetry/*` runtime import so the SDK stays code-split |
| `telemetry-otel.ts` | The OTel Web SDK implementation `telemetry.ts` loads dynamically. Must never be imported statically (see A10) |
| `ChatPanel` | Main chat UI — sends messages through `agent-loop.ts`, hosts navigation to History/Dashboard/Tasks/Rules/Settings |
| `ChatMessage` | Renders one chat bubble with an optional insert-into-email action; defers `MarkdownContent` via `React.lazy` and shows escaped plain text meanwhile |
| `MarkdownContent` | Sanitized Markdown rendering (schema, URL allowlist, component overrides). Code-split — keep it off the initial render path (see A10) |
| `QuickActions` | One-tap summarize/draft/folder-suggest/tag-suggest actions above the chat input |
| `EmailInsightBanner` | Shows urgency + suggested action for the currently open email |
| `DashboardPanel` | Mailbox overview (unread, needs-reply, meetings, categories) + AI summary |
| `HistoryPanel` | Browse/resume/delete past conversations |
| `TasksPanel` | Follow-up task list management |
| `RulesPanel` | Create/edit triage rules and trigger a triage run |
| `SettingsPanel` | AI Model / Mailbox / Writing Style / Advanced settings tabs; opens automatically when the API key is missing |

---

## B6 · PROJECT-SPECIFIC CONSTRAINTS

- **Performance budgets** (A10): production `taskpane.js` **< 1 MB** · task pane initial load
  ≤ 500 ms (B3). The 1 MB figure replaces the generic < 500 KB default in A10: Fluent UI v9 +
  React alone are ~700 KiB and this add-in loads from an HTTPS host, not a cold mobile network.
  Current: **729 KiB** — see the A10 measurement table before attempting further reduction.
- HTTPS required — Office add-ins refuse to load from HTTP in production
- Office.js must be served from `https://appsforoffice.microsoft.com/lib/1/hosted/office.js` (CDN) — never bundle it
- API keys are never logged, never sent to any server other than the configured AI endpoint
- `roamingSettings` has a 32KB total limit — suitable for three short string fields
- Tested surfaces: Outlook on the web (Edge/Chrome), Outlook for Windows (M365), Outlook for Mac
- Minimum Outlook requirement set: **1.5** (covers `categories.addAsync` and `body.setAsync`) —
  declared identically in both manifests (`manifest.json` extension + runtime `capabilities`,
  `manifest.xml` `DefaultMinVersion`). Do not gate lower: a client below 1.5 would install the
  add-in and then fail on categorize/insert. `SupportsNoItemContext` needs 1.13 but is declared as
  graceful degradation, *not* as a gate — raising the gate to 1.13 would hide the ribbon buttons
  entirely on 1.5-1.12 clients
- AI responses are user-facing — if the AI returns invalid JSON (CategoriesTab), surface a clear error rather than crashing
- Telemetry (ADR-006) is opt-in and off by default — no automatic collection. The OTLP endpoint and
  auth token are always user/org-configured (`settings.ts`/`config.json`, same mechanism as the AI
  provider fields), never a built-in default vendor. Exported spans carry only structural fields
  (tool name, duration, token counts, model name, error class) — never email/AI content

---

## B7 · EXTERNAL INTEGRATIONS

| System | Role | Protocol | Notes |
|--------|------|----------|-------|
| OpenAI-compatible API | AI inference | HTTPS REST (`/chat/completions`) | Base URL + API key configurable by user; default `https://api.openai.com/v1` |
| Office.js CDN | Outlook JS API | Script tag | Served from `https://appsforoffice.microsoft.com/lib/1/hosted/office.js` |
| GitHub Container Registry (GHCR) | Primary Docker image build target | Docker registry API | `docker.yml`; authenticated via the built-in `GITHUB_TOKEN`, no external secret |
| Scaleway Container Registry | Retagged copy of the GHCR image (no rebuild) | Docker registry API | `deploy-scaleway.yml`; endpoint in the `SCW_CONTAINER_REGISTRY_ENDPOINT` GitHub secret (docs/deployment-scaleway.md) |
| Scaleway Serverless Containers | Container hosting | Scaleway API (via `scw` CLI) | `deploy-scaleway.yml`; gated by the `production` GitHub Environment |
| OTLP-compatible telemetry endpoint | Operational tracing (opt-in) | OTLP/HTTP (`traces`) | `telemetry.ts` (ADR-006); endpoint + token configurable per user or via `config.json`; default self-hosted Langfuse, never auto-enabled, no vendor hardcoded |

---

## B8 · TEAM CONTEXT & WORKFLOW

```
Main branches    : main
Merge strategy   : PR with review — squash merge onto main
Environments     : local dev (sideloaded) → production (Docker on Scaleway Serverless Containers,
                   or any generic HTTPS static host)
Code review      : required before merge to main
Deploy gate      : CI/CD — docker.yml builds/pushes the image to GHCR (multi-arch) on every push
                   to main and on `vX.Y.Z` tags; a tag push additionally triggers
                   deploy-scaleway.yml (via workflow_run), which retags the image into Scaleway
                   Container Registry and redeploys, gated by the `production` GitHub Environment
                   (configure required reviewers there for a manual approval step). For a
                   non-Docker static host, the deploy gate stays manual: copy dist/ to the HTTPS
                   host, update manifest SourceLocation URLs (docs/deployment.md).
```

### Plan ↔ GitHub issue — the shared reference

Every plan approved for implementation gets a **mirror GitHub issue** in `ffurlanetto/ai-assistant`,
created in the same movement as the plan (A1, step 2):

- **Title:** `AI-NNN: <plan title>` — `NNN` is the next free number across existing issues. The title
  is the shared reference: searchable and clickable in both directions.
- **Body:** the plan's Context, Acceptance criteria, and Dependencies, then a link to the plan
  document under `docs/superpowers/plans/YYYY-MM-DD-<slug>.md`. The plan document is the full
  detail; the issue is the entry point.
- **Labels:** type (`enhancement` / `bug` / `documentation` / `security`), plus `good first issue`
  on a small self-contained ticket and `help wanted` when it needs access or expertise this repo
  cannot provide.
- Once the issue number is known, the plan document references it back (`(issue #NN)`). A plan with
  no issue, or an issue with no plan, is a broken pair — fix it rather than working around it.

### External contributor issue → plan first

When someone opens an issue that matches no existing plan, run `/triage-issue <number>`: it produces
the missing `AI-NNN` plan from what the issue actually says, then links the two (retitle, comment
pointing at the plan, labels).

**Never implement straight from an external issue.** The same plan-before-code discipline applies as
for an internal request, with the same expectation of explicit approval before any commit. Retitling
and commenting on the issue is triage and needs no approval; committing the plan does.
