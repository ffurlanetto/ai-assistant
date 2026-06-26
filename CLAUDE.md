# CLAUDE.md
<!-- Part A: common kernel — do not modify | Part B: fill in per project — replace all <angle brackets> -->

---

# PART A — COMMON KERNEL

---

## A1 · CORE RULE: PLAN FIRST

**For every request, without exception:**

1. **ANALYZE** the request — impacts, dependencies, regression risks
2. **WRITE** a structured plan (format: `/plan` command)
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
| `/bootstrap [scope]` | Generate minimal starter code — structure, health check, hello world, tests |
| `/adr [decision]` | Create a numbered ADR in `docs/adr/` |
| `/review` | Quality + security + performance review of session code |
| `/security-audit [scope]` | Targeted security audit: secrets, crypto, auth, injection |
| `/debug [problem]` | Systematic debugging: reproduce → isolate → fix |

---

## A8 · OBSERVABILITY

**Tracing**: instrument HTTP entry points, events, and jobs with **OpenTelemetry** · propagate `traceparent` header · never generate trace-id manually · export target defined in B6

**Metrics** (Prometheus format): request latency histogram (P50/P95/P99) · error rate per HTTP code · request volume · business metrics defined in B6

**Health checks**: `GET /health/live` (process alive) · `GET /health/ready` (dependencies reachable) · return `503` if critical dependency unavailable

**Rules**: no trace-id in public API responses · error spans include message + type, not full stack trace · no PII in metric labels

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

Performance anti-patterns checklist: see `/review` grid.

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
Infra     : Static HTTPS hosting required (Office add-ins must be served over HTTPS)
CI/CD     : GitHub Actions (.github/workflows/quality-gate.yml)
```

---

## B3 · LANGUAGE / FRAMEWORK-SPECIFIC STANDARDS

> Content injected by `init.sh` from `.claude/presets/<stack>.md`. To switch stacks, re-run `init.sh` or paste a preset manually.

<!-- preset: office-addin -->

# Preset B3 — Office Add-in (TypeScript / React / Fluent UI)

> Copy-paste this block into the **B3** section of CLAUDE.md, then adapt.
> Targets: Excel · Word · PowerPoint · Outlook (task pane, content, mail add-ins).
> Scaffold: `yo office` (Yeoman) or Microsoft 365 Agents Toolkit.

---

### Code conventions

#### Separation of concerns — mandatory
- **Never call Office.js APIs inside React components** — all `Office.run()` / `Excel.run()` calls go in a dedicated layer (`src/taskpane/office-document.ts` or `src/taskpane/office-*.ts`)
- Components receive data and callbacks only — they never import `office-js` directly
- This makes unit testing possible: Office.js is mocked at the boundary, components are tested with React Testing Library

#### Office.js patterns
- Always gate code behind `Office.onReady()` before touching any API
- Use `Excel.run()` / `Word.run()` / `PowerPoint.run()` — never the global `context` directly
- Batch all reads then all writes within a single `run()` block — call `context.sync()` **once** at the end, never inside a loop
- `context.load()` only the properties you actually read — never load the entire object graph
- For large datasets: build a 2D array, then assign `range.values = array` in one shot — never write cell by cell
- Cache `Range` / `Table` / `Worksheet` references across operations within the same `run()` block
- Use `application.suspendScreenUpdatingUntilNextSync()` for batch Excel operations (suppress intermediate redraws)

```typescript
// ✅ Correct pattern — one sync, batched reads and writes
async function writeData(data: string[][]): Promise<void> {
  await Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    const range = sheet.getRange(`A1:${columnLetter(data[0].length)}${data.length}`);
    range.values = data;
    await context.sync();
  });
}

// ❌ Anti-pattern — sync inside loop
async function writeDataSlow(rows: string[]): Promise<void> {
  await Excel.run(async (context) => {
    for (const [i, row] of rows.entries()) {
      context.workbook.worksheets.getActiveWorksheet().getRange(`A${i + 1}`).values = [[row]];
      await context.sync(); // ← blocks on every iteration
    }
  });
}
```

#### Error handling (extends A3)
- Catch `OfficeExtension.Error` separately from generic errors — it carries an `.code` (e.g. `ItemNotFound`, `InvalidArgument`)
- Terminal errors (invalid document state, missing permissions): show user-facing message via Fluent UI `MessageBar`, log detail to structured log
- Transient errors (network, sync timeout): retry with exponential backoff
- Never expose internal error messages to the user — map to human-readable strings

```typescript
try {
  await Excel.run(async (context) => { /* ... */ });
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
- Mock at the module boundary (`src/taskpane/office-document.ts`), not inside components
- Integration / E2E: manual sideloading or `office-addin-debugging` during development
- Test the Office layer separately: inject a fake context, assert calls and state
- Minimum coverage: 80% on the Office document layer and custom hooks
- Naming pattern: `[Subject]_[Scenario]_[ExpectedResult]`

```typescript
// vitest.setup.ts — global Office.js mock
const mockSync = vi.fn().mockResolvedValue(undefined);
const mockExcelRun = vi.fn((callback) => callback({ sync: mockSync }));

vi.stubGlobal("Excel", { run: mockExcelRun });
vi.stubGlobal("Office", {
  onReady: (cb: (info: unknown) => void) => cb({ host: "Excel", platform: "PC" }),
  HostType: { Excel: "Excel", Word: "Word", PowerPoint: "PowerPoint", Outlook: "Outlook" },
  context: { document: { settings: { get: vi.fn(), set: vi.fn() } } },
});
```

### Lint & Quality

- ESLint with `@typescript-eslint/recommended` — zero warnings
- Prettier for formatting
- `tsc --noEmit` — zero type errors
- `office-addin-lint` (if using Yeoman scaffold) or custom rules
- `npx office-addin-manifest validate manifest.xml` must pass in CI

### Commands (B4)

```bash
# Install
npm install

# Install HTTPS dev certs (once per machine — required by Office)
npx office-addin-dev-certs install

# Dev — sideload in desktop Office
npm start

# Dev — sideload in Office on the web
npm run start -- web --document https://<sharepoint-or-onedrive-url>

# Test
npm run test               # Vitest unit tests
npm run test:coverage      # Coverage report

# Lint
npm run lint               # ESLint
npx tsc --noEmit           # Type check

# Validate manifest
npx office-addin-manifest validate manifest.xml

# Build (production bundle)
npm run build

# Stop / unregister add-in after testing
npx office-addin-debugging stop manifest.xml
```

### Typical structure

```
src/
├── taskpane/
│   ├── index.html             # Task pane HTML shell
│   ├── index.tsx              # React entry point — Office.onReady gate
│   ├── App.tsx                # Root component — FluentProvider + routing
│   ├── office-document.ts     # ALL Office.js API calls live here
│   └── components/            # Pure UI components — no Office.js imports
│       ├── Header.tsx
│       └── <Feature>/
│           ├── <Feature>.tsx
│           └── <Feature>.test.tsx
├── commands/
│   └── commands.ts            # Function commands (no UI, triggered by ribbon)
└── shared/
    └── officeHelpers.ts       # Shared utilities (type guards, retry logic)
assets/
├── icon-16.png                # Required icon sizes for manifest
├── icon-32.png
├── icon-64.png
└── icon-80.png
manifest.xml                   # Add-in manifest (or manifest.json for unified)
webpack.config.js              # Dev (hot reload) + Prod (minified) configs
```

### manifest.xml baseline (task pane)

```xml
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
           xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
           xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"
           xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides"
           xsi:type="TaskPaneApp">

  <!-- Replace with a real GUID: https://www.guidgenerator.com -->
  <Id>00000000-0000-0000-0000-000000000000</Id>
  <Version>1.0.0.0</Version>
  <ProviderName><company></ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="<project>"/>
  <Description DefaultValue="<description>"/>
  <SupportUrl DefaultValue="https://<your-support-url>"/>

  <Permissions>ReadWriteDocument</Permissions>   <!-- use minimum needed -->

  <DefaultSettings>
    <SourceLocation DefaultValue="https://localhost:3000/taskpane.html"/>
  </DefaultSettings>

  <Hosts>
    <Host Name="Workbook"/>   <!-- Excel: Workbook | Word: Document | PPT: Presentation -->
  </Hosts>

  <!-- Add additional domains your add-in navigates to -->
  <AppDomains>
    <!-- <AppDomain>https://api.example.com</AppDomain> -->
  </AppDomains>

  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
      <Host xsi:type="Workbook">
        <DesktopFormFactor>
          <GetStarted>
            <Title resid="GetStarted.Title"/>
            <Description resid="GetStarted.Description"/>
            <LearnMoreUrl resid="LearnMoreUrl"/>
          </GetStarted>
          <FunctionFile resid="Commands.Url"/>
          <ExtensionPoint xsi:type="PrimaryCommandSurface">
            <OfficeTab id="TabHome">
              <Group id="CommandsGroup">
                <Label resid="CommandsGroup.Label"/>
                <Icon>
                  <bt:Image size="16" resid="Icon.16x16"/>
                  <bt:Image size="32" resid="Icon.32x32"/>
                  <bt:Image size="80" resid="Icon.80x80"/>
                </Icon>
                <Control xsi:type="Button" id="TaskpaneButton">
                  <Label resid="TaskpaneButton.Label"/>
                  <Supertip>
                    <Title resid="TaskpaneButton.Label"/>
                    <Description resid="TaskpaneButton.Tooltip"/>
                  </Supertip>
                  <Icon>
                    <bt:Image size="16" resid="Icon.16x16"/>
                    <bt:Image size="32" resid="Icon.32x32"/>
                    <bt:Image size="80" resid="Icon.80x80"/>
                  </Icon>
                  <Action xsi:type="ShowTaskpane">
                    <TaskpaneId>ButtonId1</TaskpaneId>
                    <SourceLocation resid="Taskpane.Url"/>
                  </Action>
                </Control>
              </Group>
            </OfficeTab>
          </ExtensionPoint>
        </DesktopFormFactor>
      </Host>
    </Hosts>
    <Resources>
      <bt:Images>
        <bt:Image id="Icon.16x16" DefaultValue="https://localhost:3000/assets/icon-16.png"/>
        <bt:Image id="Icon.32x32" DefaultValue="https://localhost:3000/assets/icon-32.png"/>
        <bt:Image id="Icon.80x80" DefaultValue="https://localhost:3000/assets/icon-80.png"/>
      </bt:Images>
      <bt:Urls>
        <bt:Url id="Commands.Url"   DefaultValue="https://localhost:3000/commands.html"/>
        <bt:Url id="Taskpane.Url"   DefaultValue="https://localhost:3000/taskpane.html"/>
        <bt:Url id="LearnMoreUrl"   DefaultValue="https://<your-support-url>"/>
      </bt:Urls>
      <bt:ShortStrings>
        <bt:String id="GetStarted.Title"        DefaultValue="Get started with <project>"/>
        <bt:String id="CommandsGroup.Label"     DefaultValue="<project>"/>
        <bt:String id="TaskpaneButton.Label"    DefaultValue="Open <project>"/>
      </bt:ShortStrings>
      <bt:LongStrings>
        <bt:String id="GetStarted.Description"  DefaultValue="<description>"/>
        <bt:String id="TaskpaneButton.Tooltip"  DefaultValue="Opens the <project> task pane."/>
      </bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>
```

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

### Recommended dependencies

```bash
# Scaffold (one-time — generates manifest, webpack config, and base structure)
npm install -g yo generator-office
yo office

# Office.js
npm install office-js
npm install --save-dev @types/office-js

# UI
npm install @fluentui/react-components

# Dev tooling
npm install --save-dev office-addin-dev-certs office-addin-debugging office-addin-manifest
npm install --save-dev webpack webpack-cli webpack-dev-server ts-loader

# Test
npm install --save-dev vitest @testing-library/react @testing-library/jest-dom jsdom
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
- [ ] Unique GUID — not the scaffold placeholder
- [ ] `<Permissions>` set to minimum needed (`ReadDocument` not `ReadWriteDocument` if read-only)
- [ ] `<AppDomains>` lists only domains actually used — no wildcards
- [ ] All `SourceLocation` URLs use HTTPS — no HTTP
- [ ] `npx office-addin-manifest validate manifest.xml` passes in CI

**Client-side security**
- [ ] No secrets, API keys, or credentials in any JS/TS file — proxy via backend
- [ ] No `innerHTML` with unsanitized input — use `innerText` or `toStaticHTML()`
- [ ] Sensitive operations confirmed via `Office.context.ui.displayDialogAsync()` (outside the iframe)
- [ ] CSP header set on your hosted server — no `unsafe-inline` if avoidable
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
npm run validate                                     # validate manifest.xml
npm run build                                        # production bundle to dist/
npm run stop                                         # unregister add-in after testing
```

---

## B5 · PROJECT ARCHITECTURE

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
│   │   ├── taskpane.html          HTML shell (Office.js script tag)
│   │   ├── taskpane.tsx           Entry point — Office.onReady gate
│   │   ├── App.tsx                Root — FluentProvider + tab routing + settings toggle
│   │   ├── office-mail.ts         ALL Office.js mailbox API calls (boundary module)
│   │   ├── ai-client.ts           OpenAI-compatible fetch wrapper (boundary module)
│   │   ├── settings.ts            roamingSettings R/W + AddinSettings type
│   │   └── components/
│   │       ├── TabBar.tsx         Tab nav + settings gear
│   │       ├── SettingsPanel.tsx  API key / base URL / model config form
│   │       ├── SummarizeTab.tsx   Email summarization feature
│   │       ├── DraftTab.tsx       AI reply drafting + insert-into-compose
│   │       ├── SortTab.tsx        Folder suggestion (manual move — v1)
│   │       └── CategoriesTab.tsx  Category suggestion + apply via Office.js
│   └── commands/
│       └── commands.ts            Ribbon function commands (no task pane)
├── tests/
│   ├── vitest.setup.ts            Global Office.js mocks
│   ├── settings.test.ts
│   ├── ai-client.test.ts
│   ├── office-mail.test.ts
│   └── components/
│       └── *.test.tsx
├── manifest.xml                   Outlook add-in manifest
└── webpack.config.js              Dev (hot reload) + Prod (minified)
```

| Component | Responsibility |
|-----------|---------------|
| `office-mail.ts` | All Office.js calls — read email, insert reply, apply categories |
| `ai-client.ts` | POST to OpenAI-compatible `/chat/completions` — reads config from settings |
| `settings.ts` | Load/save `AddinSettings` via `roamingSettings` |
| `SummarizeTab` | Summarize button → AI → display result |
| `DraftTab` | Optional instruction + Generate → AI → editable draft → Insert |
| `SortTab` | Suggest folder → display + copy to clipboard |
| `CategoriesTab` | Suggest categories → checkbox select → apply via `office-mail.ts` |
| `SettingsPanel` | Base URL + API key + model form; opens automatically when key missing |

---

## B6 · PROJECT-SPECIFIC CONSTRAINTS

- HTTPS required — Office add-ins refuse to load from HTTP in production
- Office.js must be served from `https://appsforoffice.microsoft.com/lib/1/hosted/office.js` (CDN) — never bundle it
- API keys are never logged, never sent to any server other than the configured AI endpoint
- `roamingSettings` has a 32KB total limit — suitable for three short string fields
- Tested surfaces: Outlook on the web (Edge/Chrome), Outlook for Windows (M365), Outlook for Mac
- Minimum Outlook requirement set: 1.5 (covers `categories.addAsync` and `body.setAsync`)
- AI responses are user-facing — if the AI returns invalid JSON (CategoriesTab), surface a clear error rather than crashing

---

## B7 · EXTERNAL INTEGRATIONS

| System | Role | Protocol | Notes |
|--------|------|----------|-------|
| OpenAI-compatible API | AI inference | HTTPS REST (`/chat/completions`) | Base URL + API key configurable by user; default `https://api.openai.com/v1` |
| Office.js CDN | Outlook JS API | Script tag | Served from `https://appsforoffice.microsoft.com/lib/1/hosted/office.js` |

---

## B8 · TEAM CONTEXT & WORKFLOW

```
Main branches    : main
Merge strategy   : PR with review
Environments     : local dev (sideloaded) → production (HTTPS static host)
Code review      : required before merge to main
Deploy gate      : manual — copy dist/ to HTTPS host, update manifest SourceLocation URLs
```
