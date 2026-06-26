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
