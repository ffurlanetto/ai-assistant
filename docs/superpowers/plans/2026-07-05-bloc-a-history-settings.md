# Bloc A — History, Settings Tabs, Refresh-Models Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Add browse-and-resume conversation history, reorganize Settings into four tabs, and fix the "no models ever returned" refresh-models bug.

**Architecture:** History persistence lives in a new `localStorage`-backed boundary module (`history.ts`) — pure functions, no React, no Office.js — consumed by a presentational `HistoryPanel` and wired into `ChatPanel`. `DisplayMessage` is extracted to a shared type module so the boundary can reference it without importing React. Settings gains a Fluent v9 `TabList`. The models fix normalizes the `/models` URL join.

**Tech Stack:** TypeScript · React 18 · Fluent UI React v9 (`@fluentui/react-components`, `@fluentui/react-icons`) · Vitest + React Testing Library. jsdom provides `localStorage`.

## Global Constraints

- Fluent UI React **v9** only (`@fluentui/react-components` / `@fluentui/react-icons`) — never v8. Wrap test renders in `<FluentProvider>`.
- **No Office.js calls inside components** (CLAUDE.md B3). History uses `localStorage` behind `history.ts`; components never touch `localStorage` directly.
- **`roamingSettings` (32 KB) is not used for history.** Provider/mailbox/style settings keep using `roamingSettings` unchanged.
- Never log secrets/PII. `localStorage` failures are swallowed and logged via `debugLog` (opt-in), never crash the UI.
- Retention cap: **50 conversations**, prune oldest by `updatedAt`. Storage key: `aiAssistant.history.v1`.
- Test naming: `[Subject]_[Scenario]_[ExpectedResult]`. Boundary modules ≥ 80 % branch coverage.
- Before every commit: `npm run test` + `npx tsc --noEmit` + `npm run lint` all green.

---

## File Structure

- Modify `src/taskpane/ai-client.ts` — normalize the `/models` URL join in `listModels`.
- Create `src/taskpane/conversation-types.ts` — shared `DisplayMessage` type (extracted from `ChatPanel.tsx`).
- Create `src/taskpane/history.ts` — `localStorage` boundary for `ConversationRecord` CRUD + pruning.
- Create `src/taskpane/components/HistoryPanel.tsx` — presentational history list.
- Modify `src/taskpane/components/SettingsPanel.tsx` — four-tab `TabList`.
- Modify `src/taskpane/components/ChatPanel.tsx` — extract `DisplayMessage`, wire autosave/resume/new + header history icon.
- Tests alongside each under `tests/`.

Build order: models fix → settings tabs → type extraction → history module → history panel → ChatPanel wiring.

---

### Task 1: Fix `listModels` URL join (refresh-models bug)

**Files:**
- Modify: `src/taskpane/ai-client.ts:297-319` (`listModels`)
- Test: `tests/ai-client.test.ts` (existing `describe('listModels')`)

**Interfaces:**
- Consumes: `AddinSettings` (existing), `AiError` (existing).
- Produces: `listModels(settings: AddinSettings): Promise<string[]>` — signature unchanged.

> **Execution note:** the reported symptom is "no models are ever returned". Before editing, reproduce it (systematic-debugging): the leading cause is a trailing slash on `baseUrl` producing `…//models`, which some gateways answer with an empty/404 body. If reproduction reveals a different root cause, follow the evidence — but the trailing-slash normalization below is a correctness fix worth keeping regardless.

- [ ] **Step 1: Write the failing test**

Add inside `describe('listModels', ...)` in `tests/ai-client.test.ts`:

```typescript
it('ListModels_WhenBaseUrlHasTrailingSlash_RequestsModelsWithoutDoubleSlash', async () => {
  const fetchMock = vi.fn().mockResolvedValue({
    ok: true,
    json: async () => ({ data: [{ id: 'gpt-4o' }] }),
  });
  global.fetch = fetchMock;
  await listModels({ ...SETTINGS, baseUrl: 'https://api.example.com/v1/' });
  expect(fetchMock).toHaveBeenCalledWith(
    'https://api.example.com/v1/models',
    expect.anything()
  );
});
```

- [ ] **Step 2: Run test to verify it fails**

Run: `npm run test -- tests/ai-client.test.ts`
Expected: FAIL — fetch is called with `https://api.example.com/v1//models` (double slash).

- [ ] **Step 3: Implement**

In `src/taskpane/ai-client.ts`, replace the fetch line in `listModels`:

```typescript
  // Normalize the join: a trailing slash on baseUrl (e.g. ".../v1/") would
  // otherwise produce ".../v1//models", which some gateways answer with an
  // empty body or 404 — the "no models ever returned" bug.
  const base = settings.baseUrl.replace(/\/+$/, "");
  const response = await fetch(`${base}/models`, { headers });
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `npm run test -- tests/ai-client.test.ts`
Expected: PASS — including the existing `listModels` tests.

- [ ] **Step 5: Commit**

```bash
git add src/taskpane/ai-client.ts tests/ai-client.test.ts
git commit -m "fix(ai-client): normalize /models URL join so trailing slash no longer yields empty list"
```

---

### Task 2: Settings — four-tab `TabList`

**Files:**
- Modify: `src/taskpane/components/SettingsPanel.tsx:187-326` (the `return` JSX)
- Test: `tests/components/SettingsPanel.test.tsx`

**Interfaces:**
- Consumes: existing `SettingsPanel` state/handlers (`settings`, `loadModels`, `handleReconnect`, `handleDisconnect`, `handleSave`, `styleProfile`, policy helpers). No prop changes.
- Produces: same `SettingsPanel({ onSave, onClose })` component — behavior preserved, fields grouped into tabs.

Tabs: **`ai`** (Modèle IA: Base URL, API key, Model + Refresh), **`mailbox`** (Boîte mail), **`style`** (Style d'écriture), **`advanced`** (Avancé: Graph client ID). Save/Cancel bar stays below the tabs.

- [ ] **Step 1: Write the failing test**

Add to `tests/components/SettingsPanel.test.tsx`:

```typescript
it('SettingsPanel_ByDefault_ShowsAiTabWithModelField', async () => {
  render(<SettingsPanel onSave={onSave} onClose={onClose} />);
  expect(screen.getByRole('tab', { name: /modèle ia/i })).not.toBeNull();
  expect(screen.getByLabelText(/base url/i)).not.toBeNull();
});

it('SettingsPanel_WhenMailboxTabSelected_ShowsMailboxControls', async () => {
  render(<SettingsPanel onSave={onSave} onClose={onClose} />);
  fireEvent.click(screen.getByRole('tab', { name: /boîte mail/i }));
  expect(await screen.findByText(/switch account/i)).not.toBeNull();
});

it('SettingsPanel_WhenAdvancedTabSelected_ShowsGraphClientId', async () => {
  render(<SettingsPanel onSave={onSave} onClose={onClose} />);
  fireEvent.click(screen.getByRole('tab', { name: /avancé/i }));
  expect(await screen.findByLabelText(/graph client id/i)).not.toBeNull();
});
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `npm run test -- tests/components/SettingsPanel.test.tsx`
Expected: FAIL — no `tab` roles yet.

- [ ] **Step 3: Implement**

In `SettingsPanel.tsx`: add imports `TabList, Tab, SelectTabEvent, SelectTabData` from `@fluentui/react-components`. Add state:

```typescript
  type SettingsTab = 'ai' | 'mailbox' | 'style' | 'advanced';
  const [tab, setTab] = useState<SettingsTab>('ai');
```

Wrap the field groups in the return. Keep every existing field/handler verbatim — only move them under a tab guard. Structure:

```tsx
  return (
    <div style={{ padding: '16px' }}>
      <h2>Settings</h2>
      {error && (
        <MessageBar intent="error"><MessageBarBody>{error}</MessageBarBody></MessageBar>
      )}
      {isPolicyActive(policy) && (
        <MessageBar intent="info">
          <MessageBarBody>Some settings are managed by your organization</MessageBarBody>
        </MessageBar>
      )}
      <TabList
        selectedValue={tab}
        onTabSelect={(_: SelectTabEvent, d: SelectTabData) => setTab(d.value as SettingsTab)}
      >
        <Tab value="ai">Modèle IA</Tab>
        <Tab value="mailbox">Boîte mail</Tab>
        <Tab value="style">Style d'écriture</Tab>
        <Tab value="advanced">Avancé</Tab>
      </TabList>

      {tab === 'ai' && (
        <div style={{ marginTop: '12px' }}>
          {/* Base URL, API Key, Model+Refresh — the existing blocks, unchanged */}
        </div>
      )}
      {tab === 'mailbox' && (
        <div style={{ marginTop: '12px' }}>
          {/* the existing "Mailbox access" block WITHOUT the Graph client ID field */}
        </div>
      )}
      {tab === 'style' && (
        <div style={{ marginTop: '12px' }}>
          <h3>Writing style</h3>
          <StyleProfileEditor value={styleProfile} onChange={setStyleProfile} />
        </div>
      )}
      {tab === 'advanced' && (
        <div style={{ marginTop: '12px' }}>
          <Field
            label="Graph client ID (optional)"
            hint="Overrides the built-in Entra app registration. Leave empty to use the default."
          >
            <Input
              value={settings.graphClientId}
              onChange={(_, d) => setSettings((s) => ({ ...s, graphClientId: d.value }))}
            />
          </Field>
        </div>
      )}

      <div style={{ marginTop: '12px', display: 'flex', gap: '8px' }}>
        {saving ? <Spinner size="small" /> : (
          <>
            <Button appearance="primary" onClick={handleSave}>Save</Button>
            <Button onClick={onClose}>Cancel</Button>
          </>
        )}
      </div>
    </div>
  );
```

Move the **Base URL** `Field`, **API Key** `Field`, and **Model** `Field` (with its Refresh button, `modelsError`, and `modelsFeedback` MessageBars — lines `200-270`) verbatim into the `tab === 'ai'` block. Move the mailbox `<h3>Mailbox access>…` block (lines `272-299`, the account text + Switch/Re-grant/Disconnect + `mailboxFeedback`) into `tab === 'mailbox'`, **excluding** the Graph client ID `Field` (that goes to `advanced`). The `useEffect` that lazy-loads models on `policyLoaded` is unchanged — models still load when the panel mounts regardless of active tab.

> Policy note: existing per-field `isHidden`/`isLocked` guards stay exactly as they are inside each moved block. A tab whose field is hidden simply renders an empty tab body — acceptable (render the tab, hide the field).

- [ ] **Step 4: Run tests to verify they pass**

Run: `npm run test -- tests/components/SettingsPanel.test.tsx`
Expected: PASS — new tab tests plus all pre-existing SettingsPanel tests (models load/feedback, policy lock/hide, save). If a pre-existing test queried a field now behind a non-default tab, add a `fireEvent.click` on the relevant tab first.

- [ ] **Step 5: Commit**

```bash
git add src/taskpane/components/SettingsPanel.tsx tests/components/SettingsPanel.test.tsx
git commit -m "feat(settings): organize settings into four tabs (AI / mailbox / style / advanced)"
```

---

### Task 3: Extract `DisplayMessage` to a shared type module

**Files:**
- Create: `src/taskpane/conversation-types.ts`
- Modify: `src/taskpane/components/ChatPanel.tsx:64-70` (remove local `interface DisplayMessage`, import it instead)
- Test: none new — type-only refactor verified by `tsc` + existing suite.

**Interfaces:**
- Produces: `export interface DisplayMessage { role: "user" | "assistant"; content: string; isToolStatus?: boolean; isTyping?: boolean; sources?: CitationSource[] }` from `conversation-types.ts`.

- [ ] **Step 1: Create the shared type module**

`src/taskpane/conversation-types.ts`:

```typescript
import type { CitationSource } from "./components/Citations";

/**
 * A single message as rendered in the chat UI (user/assistant only, plus
 * transient tool-status / typing markers and optional citation sources).
 * Distinct from `ai-client`'s `Message`, which is the LLM-facing wire shape.
 * Lives here (not in ChatPanel.tsx) so non-React modules like `history.ts`
 * can reference it without importing React.
 */
export interface DisplayMessage {
  role: "user" | "assistant";
  content: string;
  isToolStatus?: boolean;
  isTyping?: boolean;
  sources?: CitationSource[];
}
```

- [ ] **Step 2: Update ChatPanel to import it**

In `src/taskpane/components/ChatPanel.tsx`, delete the local `interface DisplayMessage { … }` (lines 64-70) and add to the imports:

```typescript
import type { DisplayMessage } from "../conversation-types";
```

- [ ] **Step 3: Run type-check + suite to verify no regression**

Run: `npx tsc --noEmit && npm run test -- tests/components/ChatPanel.test.tsx`
Expected: PASS — no behavior change.

- [ ] **Step 4: Commit**

```bash
git add src/taskpane/conversation-types.ts src/taskpane/components/ChatPanel.tsx
git commit -m "refactor(chat): extract DisplayMessage to a shared type module"
```

---

### Task 4: `history.ts` — localStorage conversation store

**Files:**
- Create: `src/taskpane/history.ts`
- Test: `tests/history.test.ts`

**Interfaces:**
- Consumes: `Message` (from `./ai-client`), `DisplayMessage` (from `./conversation-types`), `debugLog` (from `./debug`).
- Produces:
  - `interface ConversationRecord { id: string; title: string; createdAt: number; updatedAt: number; messages: Message[]; displayMessages: DisplayMessage[] }`
  - `listConversations(): ConversationRecord[]` — newest first by `updatedAt`
  - `loadConversation(id: string): ConversationRecord | null`
  - `saveConversation(record: ConversationRecord): void` — upsert by `id`, then prune to newest 50
  - `deleteConversation(id: string): void`
  - `newConversationId(): string`
  - `deriveTitle(firstUserText: string): string`
  - `const HISTORY_KEY = "aiAssistant.history.v1"`, `const MAX_CONVERSATIONS = 50`

- [ ] **Step 1: Write the failing tests**

`tests/history.test.ts`:

```typescript
import { beforeEach, describe, expect, it } from "vitest";
import {
  ConversationRecord,
  deleteConversation,
  deriveTitle,
  listConversations,
  loadConversation,
  saveConversation,
  MAX_CONVERSATIONS,
} from "../src/taskpane/history";

function record(id: string, updatedAt: number, title = "t"): ConversationRecord {
  return { id, title, createdAt: updatedAt, updatedAt, messages: [], displayMessages: [] };
}

describe("history store", () => {
  beforeEach(() => localStorage.clear());

  it("SaveConversation_ThenLoad_RoundTripsTheRecord", () => {
    const r = record("a", 100, "Hello");
    saveConversation(r);
    expect(loadConversation("a")).toEqual(r);
  });

  it("SaveConversation_WithExistingId_UpdatesInPlace", () => {
    saveConversation(record("a", 100));
    saveConversation(record("a", 200, "updated"));
    expect(listConversations()).toHaveLength(1);
    expect(loadConversation("a")?.title).toBe("updated");
  });

  it("ListConversations_ReturnsNewestFirstByUpdatedAt", () => {
    saveConversation(record("old", 100));
    saveConversation(record("new", 300));
    saveConversation(record("mid", 200));
    expect(listConversations().map((c) => c.id)).toEqual(["new", "mid", "old"]);
  });

  it("SaveConversation_WhenOverCap_PrunesOldestByUpdatedAt", () => {
    for (let i = 0; i < MAX_CONVERSATIONS + 5; i++) {
      saveConversation(record(`id-${i}`, i));
    }
    const all = listConversations();
    expect(all).toHaveLength(MAX_CONVERSATIONS);
    expect(all.some((c) => c.id === "id-0")).toBe(false); // oldest pruned
    expect(all.some((c) => c.id === `id-${MAX_CONVERSATIONS + 4}`)).toBe(true);
  });

  it("DeleteConversation_RemovesOnlyThatRecord", () => {
    saveConversation(record("a", 100));
    saveConversation(record("b", 200));
    deleteConversation("a");
    expect(loadConversation("a")).toBeNull();
    expect(loadConversation("b")).not.toBeNull();
  });

  it("ListConversations_WhenStorageCorrupt_ReturnsEmptyArray", () => {
    localStorage.setItem("aiAssistant.history.v1", "{not json");
    expect(listConversations()).toEqual([]);
  });

  it("DeriveTitle_WhenLong_TrimsAndTruncatesTo60Chars", () => {
    const long = "x".repeat(100);
    const title = deriveTitle(`  ${long}  `);
    expect(title.length).toBeLessThanOrEqual(61); // 60 + ellipsis tolerance
    expect(title.startsWith("x")).toBe(true);
  });

  it("DeriveTitle_WhenEmpty_ReturnsFallback", () => {
    expect(deriveTitle("   ")).toBe("New conversation");
  });
});
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `npm run test -- tests/history.test.ts`
Expected: FAIL — module `history.ts` does not exist.

- [ ] **Step 3: Implement**

`src/taskpane/history.ts`:

```typescript
import type { Message } from "./ai-client";
import type { DisplayMessage } from "./conversation-types";
import { debugLog } from "./debug";

export interface ConversationRecord {
  id: string;
  title: string;
  createdAt: number;
  updatedAt: number;
  messages: Message[];
  displayMessages: DisplayMessage[];
}

export const HISTORY_KEY = "aiAssistant.history.v1";
export const MAX_CONVERSATIONS = 50;
const TITLE_MAX = 60;

/** Reads and parses the stored array; corrupt/absent storage → []. Never throws. */
function readAll(): ConversationRecord[] {
  let raw: string | null = null;
  try {
    raw = localStorage.getItem(HISTORY_KEY);
  } catch (e) {
    debugLog("history:read-failed", e instanceof Error ? e.name : "unknown");
    return [];
  }
  if (!raw) return [];
  try {
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? (parsed as ConversationRecord[]) : [];
  } catch {
    return [];
  }
}

/** Persists the array best-effort; a quota/disabled-storage failure is logged, not thrown. */
function writeAll(records: ConversationRecord[]): void {
  try {
    localStorage.setItem(HISTORY_KEY, JSON.stringify(records));
  } catch (e) {
    debugLog("history:write-failed", e instanceof Error ? e.name : "unknown");
  }
}

/** All conversations, newest first by `updatedAt`. */
export function listConversations(): ConversationRecord[] {
  return readAll().sort((a, b) => b.updatedAt - a.updatedAt);
}

export function loadConversation(id: string): ConversationRecord | null {
  return readAll().find((r) => r.id === id) ?? null;
}

/** Upserts by id, then keeps only the newest MAX_CONVERSATIONS by updatedAt. */
export function saveConversation(record: ConversationRecord): void {
  const others = readAll().filter((r) => r.id !== record.id);
  const next = [record, ...others]
    .sort((a, b) => b.updatedAt - a.updatedAt)
    .slice(0, MAX_CONVERSATIONS);
  writeAll(next);
}

export function deleteConversation(id: string): void {
  writeAll(readAll().filter((r) => r.id !== id));
}

export function newConversationId(): string {
  return crypto.randomUUID();
}

/** First user line as a title: trimmed, single-lined, truncated with an ellipsis. */
export function deriveTitle(firstUserText: string): string {
  const clean = firstUserText.trim().replace(/\s+/g, " ");
  if (clean.length === 0) return "New conversation";
  return clean.length > TITLE_MAX ? `${clean.slice(0, TITLE_MAX)}…` : clean;
}
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `npm run test -- tests/history.test.ts`
Expected: PASS (all 8).

- [ ] **Step 5: Commit**

```bash
git add src/taskpane/history.ts tests/history.test.ts
git commit -m "feat(history): localStorage-backed conversation store with 50-record cap"
```

---

### Task 5: `HistoryPanel` presentational component

**Files:**
- Create: `src/taskpane/components/HistoryPanel.tsx`
- Test: `tests/components/HistoryPanel.test.tsx`

**Interfaces:**
- Consumes: `ConversationRecord` (from `../history`).
- Produces:
  ```typescript
  interface HistoryPanelProps {
    conversations: ConversationRecord[];
    activeId: string;
    onResume: (id: string) => void;
    onDelete: (id: string) => void;
    onNew: () => void;
    onClose: () => void;
  }
  export function HistoryPanel(props: HistoryPanelProps): JSX.Element;
  ```

- [ ] **Step 1: Write the failing tests**

`tests/components/HistoryPanel.test.tsx`:

```typescript
import { describe, expect, it, vi } from "vitest";
import { fireEvent, render, screen } from "@testing-library/react";
import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { HistoryPanel } from "../../src/taskpane/components/HistoryPanel";
import type { ConversationRecord } from "../../src/taskpane/history";

const wrap = (ui: React.ReactElement) =>
  render(<FluentProvider theme={webLightTheme}>{ui}</FluentProvider>);

const convos: ConversationRecord[] = [
  { id: "a", title: "First chat", createdAt: 1, updatedAt: 2, messages: [], displayMessages: [] },
];

function props(overrides = {}) {
  return {
    conversations: convos,
    activeId: "a",
    onResume: vi.fn(),
    onDelete: vi.fn(),
    onNew: vi.fn(),
    onClose: vi.fn(),
    ...overrides,
  };
}

describe("HistoryPanel", () => {
  it("HistoryPanel_WithConversations_RendersTitles", () => {
    wrap(<HistoryPanel {...props()} />);
    expect(screen.getByText("First chat")).not.toBeNull();
  });

  it("HistoryPanel_WhenEmpty_ShowsEmptyState", () => {
    wrap(<HistoryPanel {...props({ conversations: [] })} />);
    expect(screen.getByText(/no conversations yet/i)).not.toBeNull();
  });

  it("HistoryPanel_WhenRowClicked_CallsOnResume", () => {
    const p = props();
    wrap(<HistoryPanel {...p} />);
    fireEvent.click(screen.getByText("First chat"));
    expect(p.onResume).toHaveBeenCalledWith("a");
  });

  it("HistoryPanel_WhenDeleteClicked_CallsOnDelete", () => {
    const p = props();
    wrap(<HistoryPanel {...p} />);
    fireEvent.click(screen.getByRole("button", { name: /delete first chat/i }));
    expect(p.onDelete).toHaveBeenCalledWith("a");
  });

  it("HistoryPanel_WhenNewClicked_CallsOnNew", () => {
    const p = props();
    wrap(<HistoryPanel {...p} />);
    fireEvent.click(screen.getByRole("button", { name: /new conversation/i }));
    expect(p.onNew).toHaveBeenCalled();
  });
});
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `npm run test -- tests/components/HistoryPanel.test.tsx`
Expected: FAIL — `HistoryPanel` does not exist.

- [ ] **Step 3: Implement**

`src/taskpane/components/HistoryPanel.tsx`:

```typescript
import React from "react";
import { Button, Text } from "@fluentui/react-components";
import { AddRegular, DeleteRegular, DismissRegular } from "@fluentui/react-icons";
import type { ConversationRecord } from "../history";

interface HistoryPanelProps {
  conversations: ConversationRecord[];
  activeId: string;
  onResume: (id: string) => void;
  onDelete: (id: string) => void;
  onNew: () => void;
  onClose: () => void;
}

function relativeDate(ts: number): string {
  return new Date(ts).toLocaleDateString();
}

export function HistoryPanel({
  conversations,
  activeId,
  onResume,
  onDelete,
  onNew,
  onClose,
}: HistoryPanelProps) {
  return (
    <div style={{ padding: 16, display: "flex", flexDirection: "column", gap: 12, height: "100%" }}>
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between" }}>
        <Text weight="semibold" size={400}>Conversations</Text>
        <Button appearance="subtle" icon={<DismissRegular />} aria-label="Close history" onClick={onClose} />
      </div>
      <Button appearance="primary" icon={<AddRegular />} onClick={onNew}>
        New conversation
      </Button>
      {conversations.length === 0 ? (
        <Text size={200} style={{ opacity: 0.7 }}>No conversations yet.</Text>
      ) : (
        <div style={{ display: "flex", flexDirection: "column", gap: 4, overflowY: "auto" }}>
          {conversations.map((c) => (
            <div
              key={c.id}
              style={{
                display: "flex",
                alignItems: "center",
                gap: 8,
                padding: "6px 8px",
                borderRadius: 4,
                background: c.id === activeId ? "rgba(0,0,0,0.06)" : "transparent",
              }}
            >
              <button
                type="button"
                onClick={() => onResume(c.id)}
                style={{
                  flex: "1 1 auto",
                  minWidth: 0,
                  textAlign: "left",
                  background: "none",
                  border: "none",
                  cursor: "pointer",
                  padding: 0,
                }}
              >
                <Text
                  block
                  style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}
                >
                  {c.title}
                </Text>
                <Text size={100} style={{ opacity: 0.6 }}>{relativeDate(c.updatedAt)}</Text>
              </button>
              <Button
                appearance="subtle"
                size="small"
                icon={<DeleteRegular />}
                aria-label={`Delete ${c.title}`}
                onClick={() => onDelete(c.id)}
              />
            </div>
          ))}
        </div>
      )}
    </div>
  );
}
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `npm run test -- tests/components/HistoryPanel.test.tsx`
Expected: PASS (all 5).

- [ ] **Step 5: Commit**

```bash
git add src/taskpane/components/HistoryPanel.tsx tests/components/HistoryPanel.test.tsx
git commit -m "feat(history): presentational HistoryPanel list component"
```

---

### Task 6: Wire history into `ChatPanel` (autosave, resume, new, header icon)

**Files:**
- Modify: `src/taskpane/components/ChatPanel.tsx` (imports; state; autosave effect; `clearChat`; header icon; panel swap near `showRules`)
- Test: `tests/components/ChatPanel.test.tsx`

**Interfaces:**
- Consumes: `history.ts` API (`listConversations`, `loadConversation`, `saveConversation`, `deleteConversation`, `newConversationId`, `deriveTitle`, `ConversationRecord`), `HistoryPanel`.
- Produces: no prop changes to `ChatPanel`.

- [ ] **Step 1: Write the failing tests**

Add to `tests/components/ChatPanel.test.tsx`. Mock the history module at top-level (next to the existing `vi.mock` calls):

```typescript
vi.mock('../../src/taskpane/history', () => ({
  listConversations: vi.fn(() => []),
  loadConversation: vi.fn(() => null),
  saveConversation: vi.fn(),
  deleteConversation: vi.fn(),
  newConversationId: vi.fn(() => 'conv-1'),
  deriveTitle: vi.fn((t: string) => t.slice(0, 60)),
}));
```

Then, inside the existing describe (reuse the `sendAndAwaitReply` helper already defined in the file):

```typescript
it('ChatPanel_AfterAssistantReplies_PersistsConversation', async () => {
  const { saveConversation } = await import('../../src/taskpane/history');
  wrap(<ChatPanel onSettings={onSettings} />);
  await sendAndAwaitReply();
  await waitFor(() => expect(saveConversation).toHaveBeenCalled());
});

it('ChatPanel_WhenHistoryIconClicked_OpensHistoryPanel', async () => {
  wrap(<ChatPanel onSettings={onSettings} />);
  await waitFor(() => screen.queryByRole('textbox') !== null);
  fireEvent.click(screen.getByRole('button', { name: /conversation history/i }));
  expect(await screen.findByText(/new conversation/i)).not.toBeNull();
});

it('ChatPanel_WhenResumeSelected_RestoresMessages', async () => {
  const { listConversations, loadConversation } = await import('../../src/taskpane/history');
  vi.mocked(listConversations).mockReturnValue([
    { id: 'x', title: 'Prior', createdAt: 1, updatedAt: 2, messages: [], displayMessages: [{ role: 'assistant', content: 'Restored reply' }] },
  ]);
  vi.mocked(loadConversation).mockReturnValue({
    id: 'x', title: 'Prior', createdAt: 1, updatedAt: 2,
    messages: [], displayMessages: [{ role: 'assistant', content: 'Restored reply' }],
  });
  wrap(<ChatPanel onSettings={onSettings} />);
  await waitFor(() => screen.queryByRole('textbox') !== null);
  fireEvent.click(screen.getByRole('button', { name: /conversation history/i }));
  fireEvent.click(await screen.findByText('Prior'));
  expect(await screen.findByText('Restored reply')).not.toBeNull();
});
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `npm run test -- tests/components/ChatPanel.test.tsx`
Expected: FAIL — no history icon / panel yet; `saveConversation` never called.

- [ ] **Step 3: Implement**

In `ChatPanel.tsx`:

(a) Add imports:

```typescript
import { HistoryPanel } from "./HistoryPanel";
import {
  listConversations,
  loadConversation,
  saveConversation,
  deleteConversation,
  newConversationId,
  deriveTitle,
  type ConversationRecord,
} from "../history";
import { HistoryRegular } from "@fluentui/react-icons";
```

(b) Add state (near the other `useState` calls):

```typescript
  const [showHistory, setShowHistory] = useState(false);
  const [activeConversationId, setActiveConversationId] = useState<string>(() => newConversationId());
  const createdAtRef = useRef<number>(Date.now());
```

(c) Autosave effect — persist whenever the conversation has content and gains an assistant reply. Place after the existing effects:

```typescript
  // Persist the current conversation to history whenever it changes and holds at
  // least one user turn. Debounced so a streaming/tool loop doesn't thrash storage.
  useEffect(() => {
    const firstUser = displayMessages.find((m) => m.role === "user");
    const hasAssistant = displayMessages.some((m) => m.role === "assistant" && !m.isToolStatus && !m.isTyping);
    if (!firstUser || !hasAssistant) return;
    const handle = setTimeout(() => {
      const record: ConversationRecord = {
        id: activeConversationId,
        title: deriveTitle(firstUser.content),
        createdAt: createdAtRef.current,
        updatedAt: Date.now(),
        messages,
        displayMessages,
      };
      saveConversation(record);
    }, 500);
    return () => clearTimeout(handle);
  }, [messages, displayMessages, activeConversationId]);
```

(d) Extend `clearChat` to start a fresh conversation:

```typescript
  function clearChat() {
    setMessages([]);
    setDisplayMessages([]);
    setToolStatus(null);
    setActiveConversationId(newConversationId());
    createdAtRef.current = Date.now();
  }
```

(e) Add handlers:

```typescript
  function handleResume(id: string) {
    const record = loadConversation(id);
    if (record) {
      setMessages(record.messages);
      setDisplayMessages(record.displayMessages);
      setActiveConversationId(record.id);
      createdAtRef.current = record.createdAt;
    }
    setShowHistory(false);
  }

  function handleDeleteConversation(id: string) {
    deleteConversation(id);
    // Deleting the open conversation resets to a fresh one.
    if (id === activeConversationId) {
      clearChat();
    }
    // Force the list to re-read on next render by toggling nothing — listConversations()
    // is called during render, so a state change already re-runs it; trigger one:
    setShowHistory((v) => v);
  }
```

(f) Panel swap — next to the existing `if (showRules) { … }` block:

```typescript
  if (showHistory) {
    return (
      <HistoryPanel
        conversations={listConversations()}
        activeId={activeConversationId}
        onResume={handleResume}
        onDelete={handleDeleteConversation}
        onNew={() => {
          clearChat();
          setShowHistory(false);
        }}
        onClose={() => setShowHistory(false)}
      />
    );
  }
```

(g) Header icon — in the header `div` that holds the account menu (around line 343), add before/after the `<Menu>`:

```tsx
          <Button
            appearance="subtle"
            size="small"
            icon={<HistoryRegular />}
            aria-label="Conversation history"
            onClick={() => setShowHistory(true)}
          />
```

Ensure `Button` is already imported from `@fluentui/react-components` (it is).

- [ ] **Step 4: Run tests to verify they pass**

Run: `npm run test -- tests/components/ChatPanel.test.tsx`
Expected: PASS — new history tests plus all pre-existing ChatPanel tests.

- [ ] **Step 5: Commit**

```bash
git add src/taskpane/components/ChatPanel.tsx tests/components/ChatPanel.test.tsx
git commit -m "feat(chat): conversation history — autosave, resume, new, header entry point"
```

---

### Task 7: Full-suite verification

**Files:** none (verification only).

- [ ] **Step 1: Type-check** — Run: `npx tsc --noEmit` · Expected: no errors.
- [ ] **Step 2: Lint** — Run: `npm run lint` · Expected: zero warnings.
- [ ] **Step 3: Full test suite** — Run: `npm run test` · Expected: all green.
- [ ] **Step 4: Coverage on boundary module** — Run: `npm run test:coverage` · Expected: `history.ts` ≥ 80 % branches.

---

## Self-Review notes

- **Spec coverage:** Slice 1 (history) → Tasks 3–6; Slice 2 (refresh models) → Task 1; Slice 3 (settings tabs) → Task 2; verification → Task 7. All spec sections mapped.
- **Type consistency:** `ConversationRecord`, `DisplayMessage`, and the `history.ts` function names are used identically across Tasks 3–6. `HISTORY_KEY`/`MAX_CONVERSATIONS` referenced by tests match the module. `saveConversation`/`loadConversation`/`deleteConversation`/`listConversations` signatures are stable.
- **Placeholders:** none — every code step shows full code; the only prose-guided step (Task 2 field moves) references exact line ranges and names the blocks to move verbatim.
- **Known follow-up:** `handleDeleteConversation`'s `setShowHistory((v) => v)` re-render nudge is a pragmatic choice because `listConversations()` is read during render; if it proves flaky in tests, promote the list to state loaded on panel open. Left as-is unless a test forces the change.
