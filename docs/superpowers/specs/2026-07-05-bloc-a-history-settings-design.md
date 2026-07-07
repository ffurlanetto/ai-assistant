# Bloc A — Conversation history, refresh-models fix, settings tabs — Design

> Design spec for the three near-term improvements on `feat/live-email-context`.
> Each is an independent slice with its own TDD commit(s). Next step after this
> spec: the implementation plan under `docs/superpowers/plans/`.

**Goal.** Three focused improvements to the Outlook add-in task pane:
1. **Conversation history** — browse past conversations and resume them.
2. **Refresh models** — investigated and **descoped**: the symptom is Ollama-side, already handled gracefully by existing UI feedback (see Slice 2).
3. **Settings tabs** — reorganize `SettingsPanel` into four tabs.

**Scope guard (YAGNI).** No cross-device sync, no server storage, no LLM-generated
titles, no full-text search over history. These are explicitly out of scope for Bloc A.

---

## Global constraints

- Fluent UI React **v9** only (`@fluentui/react-components` / `@fluentui/react-icons`) — never v8. Wrap test renders in `<FluentProvider>`.
- **No Office.js calls inside components** (CLAUDE.md B3). History persistence uses the browser `localStorage` API, isolated behind a new boundary module `src/taskpane/history.ts` (same shape as `settings.ts`); components import from it, never touch `localStorage` directly.
- `roamingSettings` (32 KB) is **not** used for history — it cannot hold conversation transcripts. Provider/mailbox/style settings continue to use `roamingSettings` unchanged.
- Never log secrets/PII. History records stay in `localStorage`; nothing is sent anywhere.
- Test naming: `[Subject]_[Scenario]_[ExpectedResult]`. Boundary modules target ≥ 80 % branch coverage.
- Full suite (`npm run test`) + `npx tsc --noEmit` + `npm run lint` green before every commit.

---

## Slice 1 — Conversation history (browse & resume)

### Data model

```typescript
// src/taskpane/history.ts
import type { Message } from "./ai-client";
import type { DisplayMessage } from "./components/ChatPanel"; // or a shared type module

export interface ConversationRecord {
  id: string;            // stable per conversation (crypto.randomUUID())
  title: string;         // first user message, truncated to ~60 chars
  createdAt: number;     // epoch ms
  updatedAt: number;     // epoch ms — used for sort + pruning
  messages: Message[];           // LLM-facing history (incl. system messages)
  displayMessages: DisplayMessage[]; // UI-facing (user/assistant + sources)
}
```

Both arrays are persisted so a resumed conversation restores the exact LLM
context **and** the exact rendered view (sources included). `DisplayMessage` is
currently declared inside `ChatPanel.tsx`; it is promoted to an exported type
(either exported from `ChatPanel.tsx` or moved to a small shared module) so
`history.ts` can reference it without importing React.

### Storage

- Single `localStorage` key: `aiAssistant.history.v1` holding a JSON array of `ConversationRecord`.
- **Retention cap: 50 conversations.** On save, if the count exceeds 50, the oldest by `updatedAt` are dropped. This bounds `localStorage` usage without a byte-accounting scheme.
- Corrupt/absent JSON degrades to an empty list (never throws) — same defensive pattern as `loadStyleProfile`.
- All writes are best-effort: a `localStorage` failure (quota, disabled storage) is caught and logged via `debugLog`, never surfaced as a crash — history is a convenience, not critical state.

### Module API (`history.ts`)

```typescript
export function listConversations(): ConversationRecord[];        // newest first (by updatedAt)
export function loadConversation(id: string): ConversationRecord | null;
export function saveConversation(record: ConversationRecord): void; // upsert + prune to 50
export function deleteConversation(id: string): void;
export function newConversationId(): string;                       // crypto.randomUUID()
export function deriveTitle(firstUserText: string): string;        // trim + truncate ~60 chars
```

Pure functions over `localStorage`; no React, no Office.js. Fully unit-testable
by stubbing `localStorage` in the Vitest setup.

### ChatPanel integration

- New state `activeConversationId: string` (initialized with `newConversationId()`).
- **Autosave**: whenever a new assistant reply lands (i.e. `displayMessages` gains an assistant entry), persist the current record via `saveConversation`, debounced (~500 ms) to avoid thrashing during streaming/tool loops. `title` is derived from the first user message; `createdAt` set once, `updatedAt` bumped each save. Empty conversations (no user message yet) are never persisted.
- **New conversation**: extend the existing `clearChat()` to also assign a fresh `activeConversationId`. Exposed via a "New conversation" affordance in the history panel (and/or header).
- **Resume**: `loadConversation(id)` → `setMessages(record.messages)`, `setDisplayMessages(record.displayMessages)`, `setActiveConversationId(id)`, close the panel.

### UX — `HistoryPanel` component

- A **history icon** (Fluent `History`/`Clock` icon button) in the `ChatPanel` header, next to the account badge.
- Clicking it opens `HistoryPanel` (same full-panel swap pattern as `RulesPanel`, gated by a `showHistory` boolean — mirrors the existing `showRules` handling).
- `HistoryPanel` is **presentational**: props are `conversations`, `activeId`, `onResume(id)`, `onDelete(id)`, `onNew()`, `onClose()`. It renders the list (title + relative date), a resume affordance per row, a delete affordance per row, and a "New conversation" button. No storage logic inside the component.
- Deleting the active conversation while it is open behaves like "New conversation" (fresh id, cleared chat) — no dangling reference.

### Tests (Slice 1)

- `history.ts`: save/load round-trip; upsert updates in place; prune keeps newest 50; corrupt JSON → `[]`; `deriveTitle` trims + truncates; quota/failure is swallowed. (≥ 80 % branches.)
- `HistoryPanel`: renders rows, fires `onResume`/`onDelete`/`onNew`/`onClose`, empty-state message.
- `ChatPanel`: autosave persists after an assistant reply; resume restores both arrays; "New conversation" clears and reassigns id; no persistence for an empty conversation.

---

## Slice 2 — Refresh models — DESCOPED

Investigation traced the "no models ever returned" symptom to the **Ollama**
provider: its `/v1/models` endpoint does not return a usable model list in the
user's environment. This is a provider/environment issue, **not** a bug in
`listModels` — no code fix is warranted.

The graceful degradation already exists in the working tree and is kept as-is:
`listModels` filters non-string `id`s, and `SettingsPanel` surfaces an explicit
empty-endpoint hint ("This endpoint returned no models — enter the model name
manually.") plus `debugLog("models:loaded", …)` instrumentation. That is the
correct behavior when a provider returns no models. No new tests or code.

> If a different provider later shows a genuine client-side defect (e.g. a
> trailing-slash `//models` join), revisit with systematic-debugging at that
> point — do not add a speculative fix now.

---

## Slice 3 — Settings in four tabs

`SettingsPanel` adopts a Fluent v9 `TabList` + `Tab` with four tabs; the existing
fields move into them unchanged:

| Tab | Contents |
|-----|----------|
| **Modèle IA** | Base URL, API key, Model combobox + Refresh models + models feedback |
| **Boîte mail** | Connected account, Switch / Re-grant / Disconnect, mailbox feedback |
| **Style d'écriture** | `StyleProfileEditor` |
| **Avancé** | Graph client ID (+ room for future technical settings) |

- The Save / Cancel bar stays **below** the tabs (shared across tabs; `handleSave` persists everything, unchanged).
- Org policy handling (`isLocked` / `isHidden`) is preserved per field within its tab. A tab whose only field is hidden by policy still renders (empty-safe) or hides gracefully — decided during implementation, defaulting to "render the tab, hide the field" to match current per-field behavior.
- Selected tab is local component state; no persistence of the last-open tab (YAGNI).

### Tests (Slice 3)

- Tab switching reveals the corresponding fields; default tab shows the model fields.
- Existing `SettingsPanel` tests (models load/feedback, policy lock/hide, save) remain green after being routed through the active tab.

---

## Build order

1. Slice 3 (settings tabs) — pure reorg of `SettingsPanel`, self-contained.
2. Slice 1 (history) — the largest, new module + component + ChatPanel wiring.

(Slice 2 / refresh-models is descoped — Ollama-side, no code work.)

Each slice is an independent commit (or a small commit series) following TDD.

---

## Out of scope / deferred to Bloc B

Dashboard, action tracking (tasks/reminders/snooze), semantic intelligence,
advanced attachment handling, Teams/Planner integration, proactive security,
compliance archiving. Captured separately in the Bloc B roadmap; each gets its
own spec → plan → implementation cycle.
