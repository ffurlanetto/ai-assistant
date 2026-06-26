# Outlook AI Assistant Add-in — Design Spec

**Date:** 2026-06-26
**Status:** Approved
**Stack:** TypeScript · React · Fluent UI v9 · Office.js (Outlook)
**Scaffold:** Yeoman + generator-office

---

## 1. Purpose

An Outlook task pane add-in that provides four AI-powered email productivity features:

- **Summarize** — generate a concise summary of the current email/thread
- **Draft** — generate a reply draft based on the current email and an optional user instruction
- **Sort** — suggest a folder to move the current message to
- **Categories** — suggest Outlook category labels to apply to the current message

The add-in calls any OpenAI-compatible API endpoint directly from the task pane (no backend). Credentials and configuration are stored in `Office.context.roamingSettings` so they roam with the user's mailbox across devices.

---

## 2. Architecture

Three strict layers — nothing crosses boundaries:

```
React UI (components/)
      ↕  callbacks + data only
Office layer (office-mail.ts)     AI layer (ai-client.ts)
      ↕                                  ↕
  Outlook JS API            OpenAI-compatible REST endpoint
```

**Named modules:**

| Module | Responsibility |
|--------|---------------|
| `office-mail.ts` | All `Office.run()` / mailbox API calls — read body, subject, sender, thread; set categories; move message |
| `ai-client.ts` | Thin fetch wrapper for any OpenAI-compatible endpoint; reads config from `settings.ts` |
| `settings.ts` | Read/write `Office.context.roamingSettings`; typed `AddinSettings` interface |

React components receive data and callbacks only — zero Office.js or fetch calls inside any component file. This makes unit testing possible without a real Office runtime.

---

## 3. Features

### 3.1 Summarize tab
- Reads current email `body.text`, `subject`, and sender via `office-mail.ts`
- POSTs to the configured AI endpoint with a summarization prompt
- Displays a 3–5 sentence summary in the task pane
- Shows a `Spinner` while the request is in flight

### 3.2 Draft tab
- Reads current email body and subject via `office-mail.ts`
- Accepts an optional user instruction (e.g. "decline politely", "ask for more details")
- POSTs to the AI endpoint with the email context + instruction
- Displays the generated reply text in an editable textarea
- **Insert** button injects the text into the compose window via `Office.context.mailbox.item.body.setAsync()`

### 3.3 Sort tab
- Reads email metadata (sender, subject, body snippet) via `office-mail.ts`
- Sends to AI with a folder-suggestion prompt
- Displays AI-suggested folder name with a **Move** confirmation button
- On confirm: moves the message via `office-mail.ts` using `Office.context.mailbox.item.move()`

### 3.4 Categories tab
- Same read flow as Sort
- AI suggests one or more Outlook category label names
- User selects from AI suggestions (checkboxes)
- On apply: sets categories via `Office.context.mailbox.item.categories.addAsync()`

### 3.5 Settings panel
- Triggered by a gear icon; slides over the tab content
- Fields:
  - **Base URL** — default: `https://api.openai.com/v1`
  - **API key** — masked input
  - **Model** — default: `gpt-4o-mini`, user-editable
- Saved to `Office.context.roamingSettings` on submit
- Missing API key: detected on startup and on each AI call → Settings panel opens automatically with an inline prompt

---

## 4. Component Tree

```
src/taskpane/
├── index.tsx                  # Office.onReady gate → ReactDOM.render
├── App.tsx                    # FluentProvider + TabBar + panel routing
├── office-mail.ts             # ALL Office.js API calls
├── ai-client.ts               # OpenAI-compatible fetch wrapper
├── settings.ts                # roamingSettings read/write + AddinSettings type
└── components/
    ├── TabBar.tsx
    ├── SummarizeTab.tsx
    ├── DraftTab.tsx
    ├── SortTab.tsx
    ├── CategoriesTab.tsx
    └── SettingsPanel.tsx
```

---

## 5. Settings Shape

```typescript
interface AddinSettings {
  baseUrl: string;   // default: "https://api.openai.com/v1"
  apiKey: string;
  model: string;     // default: "gpt-4o-mini"
}
```

Stored via `roamingSettings.set(key, value)` + `roamingSettings.saveAsync()`. Read on every AI call — no in-memory cache to avoid stale keys.

---

## 6. Error Handling

| Error type | Handler | User-facing behaviour |
|------------|---------|----------------------|
| `OfficeExtension.Error` | Caught in `office-mail.ts`; `.code` mapped to string | Fluent UI `MessageBar` (error variant) |
| AI fetch non-2xx | Caught in `ai-client.ts`; typed `AiError` returned | `MessageBar` with provider error message |
| Network failure | Caught in `ai-client.ts` | `MessageBar` "Could not reach AI provider" |
| Missing API key | Checked in `ai-client.ts` before fetch | Settings panel opens with inline prompt |

No silent catches — every `catch` either re-throws with context or produces a visible error state. `catch (e) {}` is forbidden.

---

## 7. Testing

- **Framework:** Vitest + React Testing Library
- Office.js mocked globally in `vitest.setup.ts` (mock `Excel`/`Office` globals; stub `roamingSettings`)
- `office-mail.ts` mocked at the module boundary per test file — components never import it
- `ai-client.ts` mocked with `vi.fn()` — no real HTTP calls in CI
- **Minimum coverage:** 80% branches on `office-mail.ts`, `ai-client.ts`, `settings.ts`
- **Naming:** `[Subject]_[Scenario]_[ExpectedResult]`
  - e.g. `SummarizeTab_WhenApiKeyMissing_OpensSettingsPanel`
  - e.g. `AiClient_WhenBaseUrlInvalid_ThrowsAiError`

---

## 8. Manifest

- **Type:** TaskPaneApp
- **Host:** `Mailbox` (Outlook)
- **Surfaces:** `MessageReadCommandSurface`, `MessageComposeCommandSurface`
- **Permissions:** `ReadWriteMailbox`
- **Source location:** `https://localhost:3000/taskpane.html` (dev); production URL to be configured at deploy time
- Manifest validated in CI: `npx office-addin-manifest validate manifest.xml`

---

## 9. CLAUDE.md B-section Updates

The following sections need to be filled in after scaffold:

**B1** — Project name: `ai-assistant`, type: Office Add-in (Outlook), description: AI-powered email summarization, drafting, sorting, and categorization.

**B2** — Frontend: React 18 + Fluent UI v9, Office.js; Backend: N/A; Infra: static hosting (HTTPS required).

**B4** — Commands:
```bash
npm install
npx office-addin-dev-certs install   # once per machine
npm start                             # dev — sideload in desktop Outlook
npm run test                          # Vitest unit tests
npm run test:coverage                 # with coverage report
npm run lint                          # ESLint zero warnings
npx tsc --noEmit                      # type check
npx office-addin-manifest validate manifest.xml
npm run build                         # production bundle
npx office-addin-debugging stop manifest.xml  # after testing
```

**B5** — Architecture as described in section 4 above.

---

## 10. Out of Scope (v1)

- No backend / proxy server
- No multi-account or shared mailbox support
- No streaming AI responses (request/response only)
- No Teams integration
- No Word/Excel surfaces
