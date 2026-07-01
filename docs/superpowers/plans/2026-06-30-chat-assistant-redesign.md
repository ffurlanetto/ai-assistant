# Chat-first AI Agent Redesign — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Replace the tab-based Outlook add-in with a persistent, context-aware AI agent chat interface accessible from the Outlook app bar, powered by a tool-calling agentic loop with graceful Office.js/Graph API mailbox access.

**Architecture:** A `MailboxAdapter` abstraction decouples mailbox operations from the UI; `detectAdapter()` selects a `GraphAdapter` (full access) or `OfficeJsAdapter` (EWS fallback) at runtime. The `runAgentLoop()` orchestrates multi-turn LLM calls with tool use until a plain-text reply is produced. `ChatPanel` is the single UI surface used in both the app-bar personal tab and the ribbon task pane.

**Tech Stack:** TypeScript 5, React 18, Fluent UI v9 (`@fluentui/react-components`), Office.js (Outlook), Vitest + React Testing Library.

## Implementation Status

> Last reconciled: 2026-07-01 (against commit `2f05bf5` + uncommitted working tree). Legend: ✅ done & committed · 🟡 in progress · ❌ not started.

| Task | Status | Notes |
|------|--------|-------|
| 1 · `ai-client.ts` multi-turn `sendChat` | ✅ done | Committed `5fb53fc`. 8 tests green. |
| 2 · `getEmailContext()` + test-setup mocks | ✅ done | Committed `2f05bf5`. Tests green. |
| 3 · `mailbox-adapter.ts` interface + `OfficeJsAdapter` | ✅ done | Committed `38ffe71`. Fixed EWS namespace-lookup bug, `makeEwsRequestAsync` casing, and moved `displayReplyForm` to item-level per real Office.js types (see "Task 3 blocker" note below, kept for history). 47/47 tests green. `detectAdapter()` is still the stub — completed in Task 4. |
| 4 · `GraphAdapter` + real `detectAdapter()` | ✅ done | Committed `8b82ca4`. Also fixed a SOAP-injection gap (unescaped search query/from/itemId in EWS XML) found by automated security review. 54/54 tests green. |
| 5 · `agent-loop.ts` | ✅ done | Committed `c9071ff`. Also extended `ToolDefinition` (ai-client.ts) with `enum`/`required`, missing from Task 1's type but needed by the tool schemas. 66/66 tests green. |
| 6 · `ChatMessage` component | ✅ done | Committed `310bb10`. Fixed `fontStyle:"inherit"` bug (jsdom reads literal inline style, not computed) and an ambiguous `queryByText('')` assertion. Also wired up `@testing-library/jest-dom` matchers in `vitest.setup.ts`, which were installed but never registered. |
| 7 · `QuickActions` component | ✅ done | Committed `ffd1b21`. 5/5 tests green. |
| 8 · `ChatPanel` component | ✅ done | Committed `4dd6ee6`. Stubbed `Element.scrollIntoView` in vitest.setup.ts (jsdom gap). 6/6 tests green. |
| 9 · `App.tsx` rewire + delete old tabs | ✅ done | Committed `7cc96d0`. Also deleted `SummarizeTab.test.tsx`/`SortTab.test.tsx`, which existed but were missing from the plan's own delete list. 68/68 tests green, zero tsc errors. |
| 10 · `manifest.json` app-bar + `mailRead` | ✅ done | Committed `061d773`. Added `staticTabs` (personal scope) + `mailRead` ribbon context + relabeled button. `npm run validate` still fails on a pre-existing schema error (`builtInGroupId`) confirmed present at HEAD before this change — unrelated to this task, left for follow-up. |

**Overall: all 10 tasks complete.** 68/68 tests green, zero `tsc` errors. Two known pre-existing gaps outside any task's scope: (1) `npm run validate` fails on a manifest-schema issue unrelated to staticTabs/mailRead (see Task 10 note); (2) `npm run lint` reports 87 errors because the working-tree `package.json` swapped `eslint` for `office-addin-lint`, whose config lacks `Office`/`fetch`/`URLSearchParams` globals — affects all Office.js-touching files project-wide, not something introduced by this plan's tasks.

### 🚨 Task 3 blocker — EWS XML parsing (namespace mismatch)

`parseEwsItems()` and `getEmailBody()` in `src/taskpane/mailbox-adapter.ts` mix namespaced and
un-namespaced tag lookups. `getElementsByTagName("t:Message")` uses the `t:` prefix, but the inner
field lookups (`"Subject"`, `"EmailAddress"`, `"DateTimeReceived"`, `"IsRead"`, `"Body"`, `"ItemId"`)
and `getEmailBody()`'s `getElementsByTagName("Body")` omit it. In jsdom's XML parser
`getElementsByTagName` matches the **qualified** (prefixed) name literally, so these inner lookups
never resolve → item ids come back empty and get skipped (`ListEmails`/`SearchEmails` return 0 rows),
and `getEmailBody` returns `""`.

Failing tests (all in `tests/mailbox-adapter.test.ts`):
- `ListEmails_WithTodayFilter_SendsEwsRequestAndReturnsEmailSummaries`
- `SearchEmails_WithQuery_SendsQueryStringAndReturnsResults`
- `GetEmailBody_WithItemId_SendsGetItemAndReturnsBody`

**Fix direction:** make tag lookups namespace-agnostic. Prefer
`doc.getElementsByTagNameNS(EWS_NS.T, "Subject")` (works in both real Outlook and jsdom), or match on
`el.localName`. Do **not** just prefix every lookup with `t:` — that is brittle against servers that
emit a different prefix. This defect is also latent in the plan's Task 3 reference code (Step 3 below)
and Task 4's EWS helpers; apply the same fix there.

## Global Constraints

- Office.js must be served from CDN — never bundled.
- All Office.js calls go in `office-mail.ts` or `mailbox-adapter.ts` — never inside React components.
- Components receive data and callbacks only — no direct `office-js` imports.
- No `innerHTML` with user/AI-supplied content — use `innerText` / `textContent` / `white-space: pre-wrap`.
- No hardcoded secrets; no logging of API keys or email bodies.
- Vitest + React Testing Library for all tests. Office.js always mocked in tests.
- `npm run test` and `npx tsc --noEmit` must pass after every task.
- Naming: `[Subject]_[Scenario]_[ExpectedResult]`.
- LLM model must support function/tool calling (GPT-4o, Claude 3.5+, etc.).

---

## File Map

| Action | File | Responsibility |
|--------|------|----------------|
| Modify | `src/taskpane/ai-client.ts` | Multi-turn `sendChat()` + tool-call types; replaces single-turn `chatCompletion()` |
| Modify | `src/taskpane/office-mail.ts` | Add `getEmailContext(): Promise<EmailContext \| null>` |
| Modify | `tests/vitest.setup.ts` | Add `makeEwsRequestAsync`, `getCallbackTokenAsync`, `displayNewMessageForm`, `displayReplyForm` mocks |
| Create | `src/taskpane/mailbox-adapter.ts` | `MailboxAdapter` interface + `OfficeJsAdapter` (EWS) + `GraphAdapter` + `detectAdapter()` |
| Create | `src/taskpane/agent-loop.ts` | `EMAIL_TOOLS`, `buildSystemPrompt()`, `runAgentLoop()` |
| Create | `src/taskpane/components/ChatMessage.tsx` | Single message bubble (user / assistant / tool-status / typing) |
| Create | `src/taskpane/components/QuickActions.tsx` | Row of 4 quick-action chip buttons |
| Create | `src/taskpane/components/ChatPanel.tsx` | Full chat container (header + context pill + message list + input area) |
| Modify | `src/taskpane/App.tsx` | Simplified: ChatPanel + settings toggle; remove tab state |
| Delete | `src/taskpane/components/TabBar.tsx` | Replaced by ChatPanel header |
| Delete | `src/taskpane/components/SummarizeTab.tsx` | Replaced by agent chat |
| Delete | `src/taskpane/components/DraftTab.tsx` | Replaced by agent chat |
| Delete | `src/taskpane/components/SortTab.tsx` | Replaced by agent chat |
| Delete | `src/taskpane/components/CategoriesTab.tsx` | Replaced by agent chat |
| Delete | `tests/components/CategoriesTab.test.tsx` | Deleted component |
| Delete | `tests/components/DraftTab.test.tsx` | Deleted component |
| Modify | `tests/ai-client.test.ts` | Replace `chatCompletion` tests with `sendChat` tests |
| Modify | `tests/office-mail.test.ts` | Add `getEmailContext` tests |
| Create | `tests/mailbox-adapter.test.ts` | Adapter tests (both implementations) |
| Create | `tests/agent-loop.test.ts` | Agent loop unit tests |
| Create | `tests/components/ChatMessage.test.tsx` | Component tests |
| Create | `tests/components/QuickActions.test.tsx` | Component tests |
| Create | `tests/components/ChatPanel.test.tsx` | Integration tests (mocked agent loop) |
| Modify | `manifest.json` | Add `staticTabs` (app bar); add `mailRead` context |

---

## Task 1: Extend ai-client.ts for multi-turn tool calling  ✅ DONE (commit 5fb53fc)

**Files:**
- Modify: `src/taskpane/ai-client.ts`
- Modify: `tests/ai-client.test.ts`

**Interfaces:**
- Removes: `chatCompletion()`, `ChatMessage` type
- Produces: `Message`, `ToolCall`, `ToolDefinition`, `ChatResponse`, `AiError` (unchanged), `sendChat(messages, tools, settings)`

- [ ] **Step 1: Write the failing tests**

Replace the entire content of `tests/ai-client.test.ts`:

```typescript
import { describe, it, expect, vi, beforeEach } from 'vitest';
import { sendChat, AiError } from '../src/taskpane/ai-client';
import type { Message, ToolDefinition, AddinSettings } from '../src/taskpane/ai-client';

const SETTINGS: AddinSettings = {
  baseUrl: 'https://api.openai.com/v1',
  apiKey: 'sk-test',
  model: 'gpt-4o-mini',
};
const MESSAGES: Message[] = [{ role: 'user', content: 'hello' }];
const NO_TOOLS: ToolDefinition[] = [];

describe('sendChat', () => {
  beforeEach(() => vi.clearAllMocks());

  it('SendChat_WithTextReply_ReturnsContent', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ choices: [{ message: { content: 'Hello!', tool_calls: undefined } }] }),
    });
    const result = await sendChat(MESSAGES, NO_TOOLS, SETTINGS);
    expect(result.content).toBe('Hello!');
    expect(result.tool_calls).toBeNull();
  });

  it('SendChat_WithToolCallReply_ReturnsToolCalls', async () => {
    const toolCall = {
      id: 'call_1',
      type: 'function' as const,
      function: { name: 'list_emails', arguments: '{"filter":"today"}' },
    };
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ choices: [{ message: { content: null, tool_calls: [toolCall] } }] }),
    });
    const result = await sendChat(MESSAGES, NO_TOOLS, SETTINGS);
    expect(result.content).toBeNull();
    expect(result.tool_calls).toEqual([toolCall]);
  });

  it('SendChat_WithTools_IncludesToolsAndToolChoiceInRequest', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ choices: [{ message: { content: 'ok' } }] }),
    });
    const tools: ToolDefinition[] = [{
      type: 'function',
      function: {
        name: 'list_emails',
        description: 'List emails',
        parameters: { type: 'object', properties: { filter: { type: 'string' } } },
      },
    }];
    await sendChat(MESSAGES, tools, SETTINGS);
    const body = JSON.parse(
      (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0][1].body as string
    );
    expect(body.tools).toHaveLength(1);
    expect(body.tool_choice).toBe('auto');
  });

  it('SendChat_WithEmptyTools_OmitsToolsFromRequest', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ choices: [{ message: { content: 'ok' } }] }),
    });
    await sendChat(MESSAGES, NO_TOOLS, SETTINGS);
    const body = JSON.parse(
      (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0][1].body as string
    );
    expect(body.tools).toBeUndefined();
    expect(body.tool_choice).toBeUndefined();
  });

  it('SendChat_WithEmptyApiKey_ThrowsWithoutFetching', async () => {
    global.fetch = vi.fn();
    await expect(
      sendChat(MESSAGES, NO_TOOLS, { ...SETTINGS, apiKey: '' })
    ).rejects.toThrow('API key is not configured');
    expect(global.fetch).not.toHaveBeenCalled();
  });

  it('SendChat_WhenProviderReturns401_ThrowsAiError', async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 401, statusText: 'Unauthorized' });
    await expect(sendChat(MESSAGES, NO_TOOLS, SETTINGS)).rejects.toThrow('AI provider error: Unauthorized');
  });

  it('SendChat_WhenResponseHasNoChoices_ThrowsAiError', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ choices: [] }),
    });
    await expect(sendChat(MESSAGES, NO_TOOLS, SETTINGS)).rejects.toThrow('AI provider returned an empty response');
  });

  it('SendChat_WhenNetworkFails_ThrowsNetworkError', async () => {
    global.fetch = vi.fn().mockRejectedValue(new TypeError('Failed to fetch'));
    await expect(sendChat(MESSAGES, NO_TOOLS, SETTINGS)).rejects.toThrow('Failed to fetch');
  });
});
```

- [ ] **Step 2: Run tests to confirm they fail**

```bash
cd /Users/ffurlanetto/Sources/ai-assistant && npm run test -- tests/ai-client.test.ts
```

Expected: failures — `sendChat` does not exist yet.

- [ ] **Step 3: Replace ai-client.ts**

```typescript
import type { AddinSettings } from "./settings";

export interface Message {
  role: "system" | "user" | "assistant" | "tool";
  content: string;
  tool_calls?: ToolCall[];
  tool_call_id?: string;
  name?: string;
}

export interface ToolCall {
  id: string;
  type: "function";
  function: { name: string; arguments: string };
}

export interface ToolDefinition {
  type: "function";
  function: {
    name: string;
    description: string;
    parameters: {
      type: "object";
      properties: Record<string, { type: string; description?: string; enum?: string[] }>;
      required?: string[];
    };
  };
}

export interface ChatResponse {
  content: string | null;
  tool_calls: ToolCall[] | null;
}

export class AiError extends Error {
  readonly errorCode?: string;
  constructor(message: string, public readonly status?: number, errorCode?: string) {
    super(message);
    this.name = "AiError";
    this.errorCode = errorCode;
  }
}

export async function sendChat(
  messages: Message[],
  tools: ToolDefinition[],
  settings: AddinSettings
): Promise<ChatResponse> {
  if (!settings.apiKey) {
    throw new AiError("API key is not configured", undefined, "NO_API_KEY");
  }

  const body: Record<string, unknown> = { model: settings.model, messages };
  if (tools.length > 0) {
    body.tools = tools;
    body.tool_choice = "auto";
  }

  const response = await fetch(`${settings.baseUrl}/chat/completions`, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      Authorization: `Bearer ${settings.apiKey}`,
    },
    body: JSON.stringify(body),
  });

  if (!response.ok) {
    throw new AiError(`AI provider error: ${response.statusText}`, response.status);
  }

  const data = (await response.json()) as {
    choices: { message: { content: string | null; tool_calls?: ToolCall[] } }[];
  };
  const message = data.choices?.[0]?.message;
  if (!message) {
    throw new AiError("AI provider returned an empty response");
  }

  return {
    content: message.content ?? null,
    tool_calls: message.tool_calls ?? null,
  };
}
```

Note: `AddinSettings` is now imported from `settings.ts` (not defined here). Add this export to `settings.ts` — it already exports `AddinSettings`, so no change needed.

- [ ] **Step 4: Run tests to confirm they pass**

```bash
npm run test -- tests/ai-client.test.ts
```

Expected: all 8 tests PASS.

- [ ] **Step 5: Type-check**

```bash
npx tsc --noEmit
```

Expected: zero errors. If errors appear from deleted callers of `chatCompletion`, they will be fixed in Task 9.

- [ ] **Step 6: Commit**

```bash
git add src/taskpane/ai-client.ts tests/ai-client.test.ts
git commit -m "feat: replace chatCompletion with multi-turn sendChat supporting tool calling"
```

---

## Task 2: Add getEmailContext() to office-mail.ts + update test setup  ✅ DONE (commit 2f05bf5)

**Files:**
- Modify: `src/taskpane/office-mail.ts`
- Modify: `tests/vitest.setup.ts`
- Modify: `tests/office-mail.test.ts`

**Interfaces:**
- Consumes: existing `readCurrentEmail()`, `Office.context.mailbox`
- Produces: `getEmailContext(): Promise<EmailContext | null>` (exported from `office-mail.ts`)

- [ ] **Step 1: Add Office.js mocks needed by later tasks**

In `tests/vitest.setup.ts`, extend the `Office.context.mailbox` mock object (add these keys alongside existing ones):

```typescript
// Add inside the mailbox mock object, after userProfile:
makeEwsRequestAsync: vi.fn(),
getCallbackTokenAsync: vi.fn(),
displayNewMessageForm: vi.fn(),
displayReplyForm: vi.fn(),
```

Full updated `tests/vitest.setup.ts`:

```typescript
import { vi } from 'vitest';

vi.stubGlobal(
  'ResizeObserver',
  class ResizeObserver {
    observe() {}
    unobserve() {}
    disconnect() {}
  }
);

vi.stubGlobal('Office', {
  onReady: (cb: (info: { host: string; platform: string }) => void) =>
    cb({ host: 'Outlook', platform: 'PC' }),
  HostType: { Outlook: 'Outlook', Excel: 'Excel', Word: 'Word' },
  CoercionType: { Text: 'text', Html: 'html' },
  AsyncResultStatus: { Succeeded: 'succeeded', Failed: 'failed' },
  context: {
    mailbox: {
      item: {
        body: {
          getAsync: vi.fn(),
          setAsync: vi.fn(),
        },
        subject: { getAsync: vi.fn() },
        from: { emailAddress: 'sender@example.com', displayName: 'Sender' },
        sender: { emailAddress: 'sender@example.com', displayName: 'Sender' },
        categories: {
          addAsync: vi.fn(),
        },
      },
      userProfile: { emailAddress: 'user@example.com' },
      makeEwsRequestAsync: vi.fn(),
      getCallbackTokenAsync: vi.fn(),
      displayNewMessageForm: vi.fn(),
      displayReplyForm: vi.fn(),
    },
    roamingSettings: {
      get: vi.fn(),
      set: vi.fn(),
      remove: vi.fn(),
      saveAsync: vi.fn((callback?: (result: { status: string }) => void) => {
        callback?.({ status: 'succeeded' });
      }),
    },
  },
});
```

- [ ] **Step 2: Write failing tests for getEmailContext**

Append to `tests/office-mail.test.ts` (keep all existing tests, add below):

```typescript
import { getEmailContext } from '../src/taskpane/office-mail';

describe('getEmailContext', () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it('GetEmailContext_WhenItemIsActive_ReturnsEmailContext', async () => {
    vi.mocked(Office.context.mailbox.item.body.getAsync).mockImplementation(
      (_: unknown, cb: (r: { status: string; value: string }) => void) => {
        cb({ status: 'succeeded', value: 'Body content' });
      }
    );
    vi.mocked(Office.context.mailbox.item.subject.getAsync).mockImplementation(
      (cb: (r: { status: string; value: string }) => void) => {
        cb({ status: 'succeeded', value: 'Test subject' });
      }
    );

    const result = await getEmailContext();

    expect(result).not.toBeNull();
    expect(result?.subject).toBe('Test subject');
    expect(result?.body).toBe('Body content');
    expect(result?.from).toBe('sender@example.com');
  });

  it('GetEmailContext_WhenReadCurrentEmailThrows_ReturnsNull', async () => {
    vi.mocked(Office.context.mailbox.item.body.getAsync).mockImplementation(
      (_: unknown, cb: (r: { status: string; error: { message: string } }) => void) => {
        cb({ status: 'failed', error: { message: 'No item' } });
      }
    );

    const result = await getEmailContext();

    expect(result).toBeNull();
  });
});
```

- [ ] **Step 3: Run tests to confirm new tests fail**

```bash
npm run test -- tests/office-mail.test.ts
```

Expected: `getEmailContext` tests fail — function not exported yet.

- [ ] **Step 4: Add getEmailContext to office-mail.ts**

Append to the bottom of `src/taskpane/office-mail.ts` (keep all existing functions):

```typescript
export async function getEmailContext(): Promise<EmailContext | null> {
  try {
    return await readCurrentEmail();
  } catch {
    return null;
  }
}
```

- [ ] **Step 5: Run tests to confirm all pass**

```bash
npm run test -- tests/office-mail.test.ts
```

Expected: all tests PASS (existing + new).

- [ ] **Step 6: Commit**

```bash
git add src/taskpane/office-mail.ts tests/office-mail.test.ts tests/vitest.setup.ts
git commit -m "feat: add getEmailContext() returning null when no item active; extend Office.js test mocks"
```

---

## Task 3: Create mailbox-adapter.ts — interface + OfficeJsAdapter  ✅ DONE (commit 38ffe71)

**Files:**
- Create: `src/taskpane/mailbox-adapter.ts`
- Create: `tests/mailbox-adapter.test.ts`

**Interfaces:**
- Produces: `EmailSummary`, `SearchOptions`, `ListFilter`, `MailboxAdapter`, `OfficeJsAdapter`, `detectAdapter()` (stub — always returns `OfficeJsAdapter`; upgraded in Task 4)

- [ ] **Step 1: Write failing tests**

Create `tests/mailbox-adapter.test.ts`:

```typescript
import { describe, it, expect, vi, beforeEach } from 'vitest';
import { OfficeJsAdapter, detectAdapter } from '../src/taskpane/mailbox-adapter';

// Helper: build a minimal EWS FindItem XML response
function makeFindItemResponse(items: { id: string; subject: string; from: string; received: string; isRead: boolean; body: string }[]): string {
  const itemsXml = items.map(item => `
    <t:Message>
      <t:ItemId Id="${item.id}" ChangeKey="CK1"/>
      <t:Subject>${item.subject}</t:Subject>
      <t:DateTimeReceived>${item.received}</t:DateTimeReceived>
      <t:From><t:Mailbox><t:EmailAddress>${item.from}</t:EmailAddress></t:Mailbox></t:From>
      <t:IsRead>${item.isRead}</t:IsRead>
      <t:Body BodyType="Text">${item.body}</t:Body>
    </t:Message>`).join('');
  return `<?xml version="1.0" encoding="utf-8"?>
    <s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/"
                xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types"
                xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages">
      <s:Body>
        <m:FindItemResponse>
          <m:ResponseMessages>
            <m:FindItemResponseMessage ResponseClass="Success">
              <m:ResponseCode>NoError</m:ResponseCode>
              <m:RootFolder>
                <t:Items>${itemsXml}</t:Items>
              </m:RootFolder>
            </m:FindItemResponseMessage>
          </m:ResponseMessages>
        </m:FindItemResponse>
      </s:Body>
    </s:Envelope>`;
}

function makeGetItemResponse(body: string): string {
  return `<?xml version="1.0" encoding="utf-8"?>
    <s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/"
                xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types"
                xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages">
      <s:Body>
        <m:GetItemResponse>
          <m:ResponseMessages>
            <m:GetItemResponseMessage ResponseClass="Success">
              <m:ResponseCode>NoError</m:ResponseCode>
              <m:Items>
                <t:Message>
                  <t:Body BodyType="Text">${body}</t:Body>
                </t:Message>
              </m:Items>
            </m:GetItemResponseMessage>
          </m:ResponseMessages>
        </m:GetItemResponse>
      </s:Body>
    </s:Envelope>`;
}

describe('OfficeJsAdapter', () => {
  let adapter: OfficeJsAdapter;

  beforeEach(() => {
    vi.clearAllMocks();
    adapter = new OfficeJsAdapter();
  });

  it('OfficeJsAdapter_Type_IsOfficejs', () => {
    expect(adapter.type).toBe('officejs');
  });

  it('ListEmails_WithTodayFilter_SendsEwsRequestAndReturnsEmailSummaries', async () => {
    const xml = makeFindItemResponse([{
      id: 'msg1',
      subject: 'Hello',
      from: 'alice@example.com',
      received: '2026-06-30T09:00:00Z',
      isRead: false,
      body: 'Body text here',
    }]);
    vi.mocked(Office.context.mailbox.makeEwsRequestAsync).mockImplementation(
      (_: unknown, cb: (r: { status: string; value: string }) => void) => {
        cb({ status: 'succeeded', value: xml });
      }
    );

    const results = await adapter.listEmails('today');

    expect(results).toHaveLength(1);
    expect(results[0].id).toBe('msg1');
    expect(results[0].subject).toBe('Hello');
    expect(results[0].from).toBe('alice@example.com');
    expect(results[0].isRead).toBe(false);
    expect(results[0].preview).toBe('Body text here');
  });

  it('ListEmails_WhenEwsFails_ThrowsError', async () => {
    vi.mocked(Office.context.mailbox.makeEwsRequestAsync).mockImplementation(
      (_: unknown, cb: (r: { status: string; error: { message: string } }) => void) => {
        cb({ status: 'failed', error: { message: 'EWS error' } });
      }
    );
    await expect(adapter.listEmails('today')).rejects.toThrow('EWS error');
  });

  it('SearchEmails_WithQuery_SendsQueryStringAndReturnsResults', async () => {
    const xml = makeFindItemResponse([{
      id: 'msg2',
      subject: 'Budget Q3',
      from: 'bob@example.com',
      received: '2026-06-29T14:00:00Z',
      isRead: true,
      body: 'Please review the budget',
    }]);
    vi.mocked(Office.context.mailbox.makeEwsRequestAsync).mockImplementation(
      (_: unknown, cb: (r: { status: string; value: string }) => void) => {
        cb({ status: 'succeeded', value: xml });
      }
    );

    const results = await adapter.searchEmails({ query: 'budget' });

    expect(results).toHaveLength(1);
    expect(results[0].subject).toBe('Budget Q3');
  });

  it('GetEmailBody_WithItemId_SendsGetItemAndReturnsBody', async () => {
    const xml = makeGetItemResponse('Full body text of the email');
    vi.mocked(Office.context.mailbox.makeEwsRequestAsync).mockImplementation(
      (_: unknown, cb: (r: { status: string; value: string }) => void) => {
        cb({ status: 'succeeded', value: xml });
      }
    );

    const body = await adapter.getEmailBody('msg1');

    expect(body).toBe('Full body text of the email');
  });

  it('DraftNewEmail_CallsDisplayNewMessageForm', async () => {
    await adapter.draftNewEmail('to@example.com', 'Subject', 'Body');
    expect(Office.context.mailbox.displayNewMessageForm).toHaveBeenCalledWith(
      expect.objectContaining({ toRecipients: ['to@example.com'], subject: 'Subject' })
    );
  });

  it('ReplyToEmail_CallsDisplayReplyForm', async () => {
    await adapter.replyToEmail('msg1', 'My reply text');
    expect(Office.context.mailbox.displayReplyForm).toHaveBeenCalledWith(
      expect.objectContaining({ htmlBody: expect.stringContaining('My reply text') })
    );
  });
});

describe('detectAdapter', () => {
  it('DetectAdapter_WhenGetCallbackTokenFails_ReturnsOfficeJsAdapter', async () => {
    vi.mocked(Office.context.mailbox.getCallbackTokenAsync).mockImplementation(
      (_: unknown, cb: (r: { status: string; error: { message: string } }) => void) => {
        cb({ status: 'failed', error: { message: 'Not available' } });
      }
    );
    const adapter = await detectAdapter();
    expect(adapter.type).toBe('officejs');
  });
});
```

- [ ] **Step 2: Run tests to confirm they fail**

```bash
npm run test -- tests/mailbox-adapter.test.ts
```

Expected: failures — module does not exist yet.

- [ ] **Step 3: Create src/taskpane/mailbox-adapter.ts**

```typescript
export interface EmailSummary {
  id: string;
  subject: string;
  from: string;
  receivedAt: string;
  isRead: boolean;
  preview: string;
}

export interface SearchOptions {
  query?: string;
  dateFrom?: string;
  dateTo?: string;
  from?: string;
}

export type ListFilter = "today" | "unread" | "needs_reply";

export interface MailboxAdapter {
  readonly type: "graph" | "officejs";
  listEmails(filter: ListFilter, folder?: string): Promise<EmailSummary[]>;
  searchEmails(options: SearchOptions): Promise<EmailSummary[]>;
  getEmailBody(itemId: string): Promise<string>;
  draftNewEmail(to: string, subject: string, body: string): Promise<void>;
  replyToEmail(itemId: string, body: string): Promise<void>;
}

// ─── EWS helpers ────────────────────────────────────────────────────────────

const EWS_NS = {
  SOAP: "http://schemas.xmlsoap.org/soap/envelope/",
  T: "http://schemas.microsoft.com/exchange/services/2006/types",
  M: "http://schemas.microsoft.com/exchange/services/2006/messages",
};

function ewsEnvelope(bodyContent: string): string {
  return `<?xml version="1.0" encoding="utf-8"?>
<soap:Envelope xmlns:soap="${EWS_NS.SOAP}" xmlns:t="${EWS_NS.T}" xmlns:m="${EWS_NS.M}">
  <soap:Header><t:RequestServerVersion Version="Exchange2013"/></soap:Header>
  <soap:Body>${bodyContent}</soap:Body>
</soap:Envelope>`;
}

function parseEwsItems(doc: Document): EmailSummary[] {
  const msgs = doc.getElementsByTagName("Message");
  const results: EmailSummary[] = [];
  for (let i = 0; i < msgs.length; i++) {
    const msg = msgs[i];
    const id = msg.getElementsByTagName("ItemId")[0]?.getAttribute("Id") ?? "";
    if (!id) continue;
    const subject = msg.getElementsByTagName("Subject")[0]?.textContent ?? "(no subject)";
    const from = msg.getElementsByTagName("EmailAddress")[0]?.textContent ?? "";
    const receivedAt = msg.getElementsByTagName("DateTimeReceived")[0]?.textContent ?? "";
    const isRead = msg.getElementsByTagName("IsRead")[0]?.textContent?.toLowerCase() === "true";
    const bodyText = msg.getElementsByTagName("Body")[0]?.textContent ?? "";
    results.push({ id, subject, from, receivedAt, isRead, preview: bodyText.slice(0, 200) });
  }
  return results;
}

// ─── OfficeJsAdapter ─────────────────────────────────────────────────────────

export class OfficeJsAdapter implements MailboxAdapter {
  readonly type = "officejs" as const;

  private makeEwsRequest(xml: string): Promise<Document> {
    return new Promise((resolve, reject) => {
      Office.context.mailbox.makeEwsRequestAsync(xml, (result: Office.AsyncResult<string>) => {
        if (result.status === Office.AsyncResultStatus.Failed) {
          reject(new Error(result.error?.message ?? "EWS request failed"));
          return;
        }
        resolve(new DOMParser().parseFromString(result.value, "text/xml"));
      });
    });
  }

  private findItemXml(restriction: string, queryString?: string): string {
    const restrictionBlock = queryString
      ? `<m:QueryString>${queryString}</m:QueryString>`
      : restriction
      ? `<m:Restriction>${restriction}</m:Restriction>`
      : "";
    return ewsEnvelope(`
      <m:FindItem Traversal="Shallow">
        <m:ItemShape>
          <t:BaseShape>IdOnly</t:BaseShape>
          <t:AdditionalProperties>
            <t:FieldURI FieldURI="item:Subject"/>
            <t:FieldURI FieldURI="message:From"/>
            <t:FieldURI FieldURI="item:DateTimeReceived"/>
            <t:FieldURI FieldURI="message:IsRead"/>
            <t:FieldURI FieldURI="item:Body"/>
          </t:AdditionalProperties>
          <t:BodyType>Text</t:BodyType>
        </m:ItemShape>
        <m:IndexedPageItemView MaxEntriesReturned="50" Offset="0" BasePoint="Beginning"/>
        ${restrictionBlock}
        <m:SortOrder>
          <t:FieldOrder Order="Descending">
            <t:FieldURI FieldURI="item:DateTimeReceived"/>
          </t:FieldOrder>
        </m:SortOrder>
        <m:ParentFolderIds>
          <t:DistinguishedFolderId Id="inbox"/>
        </t:ParentFolderIds>
      </m:FindItem>`);
  }

  async listEmails(filter: ListFilter): Promise<EmailSummary[]> {
    const today = new Date().toISOString().split("T")[0];
    const sevenDaysAgo = new Date(Date.now() - 7 * 24 * 60 * 60 * 1000).toISOString().split("T")[0];

    let restriction = "";
    if (filter === "today") {
      restriction = `
        <t:IsGreaterThanOrEqualTo>
          <t:FieldURI FieldURI="item:DateTimeReceived"/>
          <t:FieldURIOrConstant><t:Constant Value="${today}T00:00:00Z"/></t:FieldURIOrConstant>
        </t:IsGreaterThanOrEqualTo>`;
    } else if (filter === "unread" || filter === "needs_reply") {
      const dateFilter = `
        <t:IsGreaterThanOrEqualTo>
          <t:FieldURI FieldURI="item:DateTimeReceived"/>
          <t:FieldURIOrConstant><t:Constant Value="${sevenDaysAgo}T00:00:00Z"/></t:FieldURIOrConstant>
        </t:IsGreaterThanOrEqualTo>`;
      const unreadFilter = `
        <t:IsEqualTo>
          <t:FieldURI FieldURI="message:IsRead"/>
          <t:FieldURIOrConstant><t:Constant Value="false"/></t:FieldURIOrConstant>
        </t:IsEqualTo>`;
      restriction = `<t:And>${dateFilter}${unreadFilter}</t:And>`;
    }

    const doc = await this.makeEwsRequest(this.findItemXml(restriction));
    return parseEwsItems(doc);
  }

  async searchEmails(options: SearchOptions): Promise<EmailSummary[]> {
    const queryParts: string[] = [];
    if (options.query) queryParts.push(options.query);
    if (options.from) queryParts.push(`from:${options.from}`);

    const dateRestriction = (options.dateFrom || options.dateTo) ? `
      <t:And>
        ${options.dateFrom ? `<t:IsGreaterThanOrEqualTo>
          <t:FieldURI FieldURI="item:DateTimeReceived"/>
          <t:FieldURIOrConstant><t:Constant Value="${options.dateFrom}T00:00:00Z"/></t:FieldURIOrConstant>
        </t:IsGreaterThanOrEqualTo>` : ""}
        ${options.dateTo ? `<t:IsLessThanOrEqualTo>
          <t:FieldURI FieldURI="item:DateTimeReceived"/>
          <t:FieldURIOrConstant><t:Constant Value="${options.dateTo}T23:59:59Z"/></t:FieldURIOrConstant>
        </t:IsLessThanOrEqualTo>` : ""}
      </t:And>` : "";

    const queryString = queryParts.length > 0 ? queryParts.join(" ") : undefined;
    const doc = await this.makeEwsRequest(this.findItemXml(dateRestriction, queryString));
    return parseEwsItems(doc);
  }

  async getEmailBody(itemId: string): Promise<string> {
    const xml = ewsEnvelope(`
      <m:GetItem>
        <m:ItemShape>
          <t:BaseShape>IdOnly</t:BaseShape>
          <t:AdditionalProperties>
            <t:FieldURI FieldURI="item:Body"/>
          </t:AdditionalProperties>
          <t:BodyType>Text</t:BodyType>
        </m:ItemShape>
        <m:ItemIds>
          <t:ItemId Id="${itemId}"/>
        </m:ItemIds>
      </m:GetItem>`);
    const doc = await this.makeEwsRequest(xml);
    return doc.getElementsByTagName("Body")[0]?.textContent ?? "";
  }

  async draftNewEmail(to: string, subject: string, body: string): Promise<void> {
    Office.context.mailbox.displayNewMessageForm({
      toRecipients: [to],
      subject,
      htmlBody: `<p>${body.replace(/\n/g, "<br>")}</p>`,
    });
  }

  async replyToEmail(_itemId: string, body: string): Promise<void> {
    // Office.js reply always targets the currently selected item.
    // _itemId is accepted for interface consistency with GraphAdapter.
    Office.context.mailbox.displayReplyForm({
      htmlBody: `<p>${body.replace(/\n/g, "<br>")}</p>`,
    });
  }
}

// ─── Capability detection (Graph added in Task 4) ────────────────────────────

export async function detectAdapter(): Promise<MailboxAdapter> {
  return new OfficeJsAdapter();
}
```

- [ ] **Step 4: Run tests to confirm they pass**

```bash
npm run test -- tests/mailbox-adapter.test.ts
```

Expected: all tests PASS.

- [ ] **Step 5: Full test suite + type-check**

```bash
npm run test && npx tsc --noEmit
```

Expected: all tests pass; zero type errors.

- [ ] **Step 6: Commit**

```bash
git add src/taskpane/mailbox-adapter.ts tests/mailbox-adapter.test.ts
git commit -m "feat: add MailboxAdapter interface and OfficeJsAdapter with EWS-based mail operations"
```

---

## Task 4: Add GraphAdapter + complete detectAdapter()  ✅ DONE (commit 8b82ca4)

**Files:**
- Modify: `src/taskpane/mailbox-adapter.ts`
- Modify: `tests/mailbox-adapter.test.ts`

**Interfaces:**
- Consumes: `MailboxAdapter`, `EmailSummary`, `SearchOptions`, `ListFilter` from Task 3
- Produces: `GraphAdapter` class; updated `detectAdapter()` that returns `GraphAdapter` when a token is available

- [ ] **Step 1: Add GraphAdapter tests**

Append to `tests/mailbox-adapter.test.ts`:

```typescript
import { GraphAdapter } from '../src/taskpane/mailbox-adapter';

function makeGraphMessagesResponse(items: { id: string; subject: string; fromAddress: string; received: string; isRead: boolean; body: string }[]) {
  return {
    value: items.map(item => ({
      id: item.id,
      subject: item.subject,
      from: { emailAddress: { name: 'Sender', address: item.fromAddress } },
      receivedDateTime: item.received,
      isRead: item.isRead,
      body: { contentType: 'Text', content: item.body },
    })),
  };
}

describe('GraphAdapter', () => {
  const TOKEN = 'Bearer graph-token-123';
  let adapter: GraphAdapter;

  beforeEach(() => {
    vi.clearAllMocks();
    adapter = new GraphAdapter(TOKEN);
  });

  it('GraphAdapter_Type_IsGraph', () => {
    expect(adapter.type).toBe('graph');
  });

  it('ListEmails_WithTodayFilter_CallsGraphWithDateFilter', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => makeGraphMessagesResponse([{
        id: 'gm1',
        subject: 'Graph email',
        fromAddress: 'carol@example.com',
        received: '2026-06-30T08:00:00Z',
        isRead: true,
        body: 'Graph body text',
      }]),
    });

    const results = await adapter.listEmails('today');

    expect(results).toHaveLength(1);
    expect(results[0].id).toBe('gm1');
    expect(results[0].subject).toBe('Graph email');
    expect(results[0].from).toBe('carol@example.com');
    const url = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0][0] as string;
    expect(url).toContain('graph.microsoft.com');
    expect(url).toContain('receivedDateTime');
  });

  it('SearchEmails_WithQuery_CallsGraphSearchEndpoint', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => makeGraphMessagesResponse([]),
    });

    await adapter.searchEmails({ query: 'budget' });

    const url = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0][0] as string;
    expect(url).toContain('search=');
  });

  it('GetEmailBody_WithItemId_CallsGraphMessageEndpoint', async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ body: { contentType: 'Text', content: 'Full email body' } }),
    });

    const body = await adapter.getEmailBody('gm1');

    expect(body).toBe('Full email body');
    const url = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0][0] as string;
    expect(url).toContain('/me/messages/gm1');
  });

  it('ListEmails_WhenGraphReturnsError_ThrowsError', async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 401, statusText: 'Unauthorized' });
    await expect(adapter.listEmails('today')).rejects.toThrow('Graph API error: Unauthorized');
  });
});

describe('detectAdapter (with Graph)', () => {
  it('DetectAdapter_WhenGetCallbackTokenSucceeds_AndGraphResponds_ReturnsGraphAdapter', async () => {
    vi.mocked(Office.context.mailbox.getCallbackTokenAsync).mockImplementation(
      (_: unknown, cb: (r: { status: string; value: string }) => void) => {
        cb({ status: 'succeeded', value: 'token-abc' });
      }
    );
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ '@odata.context': 'https://graph.microsoft.com/v1.0/$metadata#users' }),
    });

    const adapter = await detectAdapter();

    expect(adapter.type).toBe('graph');
  });

  it('DetectAdapter_WhenGraphProbeFails_ReturnsOfficeJsAdapter', async () => {
    vi.mocked(Office.context.mailbox.getCallbackTokenAsync).mockImplementation(
      (_: unknown, cb: (r: { status: string; value: string }) => void) => {
        cb({ status: 'succeeded', value: 'token-abc' });
      }
    );
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 403, statusText: 'Forbidden' });

    const adapter = await detectAdapter();

    expect(adapter.type).toBe('officejs');
  });
});
```

- [ ] **Step 2: Run new tests to confirm they fail**

```bash
npm run test -- tests/mailbox-adapter.test.ts
```

Expected: `GraphAdapter` tests fail — class not exported yet.

- [ ] **Step 3: Add GraphAdapter and update detectAdapter in mailbox-adapter.ts**

Append to `src/taskpane/mailbox-adapter.ts` (replace the existing `detectAdapter` stub at the bottom):

```typescript
// ─── GraphAdapter ─────────────────────────────────────────────────────────────

const GRAPH_BASE = "https://graph.microsoft.com/v1.0";
const GRAPH_FIELDS = "$select=id,subject,from,receivedDateTime,isRead,body";

interface GraphMessage {
  id: string;
  subject: string;
  from: { emailAddress: { name: string; address: string } };
  receivedDateTime: string;
  isRead: boolean;
  body: { contentType: string; content: string };
}

export class GraphAdapter implements MailboxAdapter {
  readonly type = "graph" as const;

  constructor(private readonly token: string) {}

  private async graphGet<T>(url: string): Promise<T> {
    const response = await fetch(url, {
      headers: { Authorization: this.token, "Content-Type": "application/json" },
    });
    if (!response.ok) {
      throw new Error(`Graph API error: ${response.statusText}`);
    }
    return (await response.json()) as T;
  }

  private toSummary(msg: GraphMessage): EmailSummary {
    return {
      id: msg.id,
      subject: msg.subject ?? "(no subject)",
      from: msg.from?.emailAddress?.address ?? "",
      receivedAt: msg.receivedDateTime,
      isRead: msg.isRead,
      preview: (msg.body?.content ?? "").slice(0, 200),
    };
  }

  async listEmails(filter: ListFilter): Promise<EmailSummary[]> {
    const today = new Date().toISOString().split("T")[0];
    const sevenDaysAgo = new Date(Date.now() - 7 * 24 * 60 * 60 * 1000).toISOString().split("T")[0];

    let filterParam = "";
    if (filter === "today") {
      filterParam = `receivedDateTime ge ${today}T00:00:00Z`;
    } else if (filter === "unread") {
      filterParam = "isRead eq false";
    } else if (filter === "needs_reply") {
      filterParam = `isRead eq false and receivedDateTime ge ${sevenDaysAgo}T00:00:00Z`;
    }

    const url =
      `${GRAPH_BASE}/me/messages?${GRAPH_FIELDS}` +
      `&$filter=${encodeURIComponent(filterParam)}` +
      `&$orderby=${encodeURIComponent("receivedDateTime desc")}` +
      `&$top=50`;

    const data = await this.graphGet<{ value: GraphMessage[] }>(url);
    return data.value.map(m => this.toSummary(m));
  }

  async searchEmails(options: SearchOptions): Promise<EmailSummary[]> {
    const params = new URLSearchParams();
    params.set("$select", "id,subject,from,receivedDateTime,isRead,body");
    params.set("$top", "50");
    params.set("$orderby", "receivedDateTime desc");

    if (options.query) params.set("$search", `"${options.query}"`);

    const filters: string[] = [];
    if (options.from) filters.push(`from/emailAddress/address eq '${options.from}'`);
    if (options.dateFrom) filters.push(`receivedDateTime ge ${options.dateFrom}T00:00:00Z`);
    if (options.dateTo) filters.push(`receivedDateTime le ${options.dateTo}T23:59:59Z`);
    if (filters.length > 0) params.set("$filter", filters.join(" and "));

    const url = `${GRAPH_BASE}/me/messages?${params.toString()}`;
    const data = await this.graphGet<{ value: GraphMessage[] }>(url);
    return data.value.map(m => this.toSummary(m));
  }

  async getEmailBody(itemId: string): Promise<string> {
    const url = `${GRAPH_BASE}/me/messages/${itemId}?$select=body`;
    const msg = await this.graphGet<{ body: { content: string } }>(url);
    return msg.body?.content ?? "";
  }

  async draftNewEmail(to: string, subject: string, body: string): Promise<void> {
    Office.context.mailbox.displayNewMessageForm({
      toRecipients: [to],
      subject,
      htmlBody: `<p>${body.replace(/\n/g, "<br>")}</p>`,
    });
  }

  async replyToEmail(_itemId: string, body: string): Promise<void> {
    Office.context.mailbox.displayReplyForm({
      htmlBody: `<p>${body.replace(/\n/g, "<br>")}</p>`,
    });
  }
}

// ─── Capability detection ─────────────────────────────────────────────────────

export async function detectAdapter(): Promise<MailboxAdapter> {
  const token = await new Promise<string | null>(resolve => {
    Office.context.mailbox.getCallbackTokenAsync(
      { isRest: true },
      (result: Office.AsyncResult<string>) => {
        if (result.status === Office.AsyncResultStatus.Failed || !result.value) {
          resolve(null);
        } else {
          resolve(result.value);
        }
      }
    );
  });

  if (!token) return new OfficeJsAdapter();

  try {
    const response = await fetch(`${GRAPH_BASE}/me/mailboxSettings`, {
      headers: { Authorization: `Bearer ${token}` },
    });
    if (!response.ok) return new OfficeJsAdapter();
    return new GraphAdapter(`Bearer ${token}`);
  } catch {
    return new OfficeJsAdapter();
  }
}
```

- [ ] **Step 4: Run all mailbox adapter tests**

```bash
npm run test -- tests/mailbox-adapter.test.ts
```

Expected: all tests PASS.

- [ ] **Step 5: Full test suite + type-check**

```bash
npm run test && npx tsc --noEmit
```

Expected: all pass; zero type errors.

- [ ] **Step 6: Commit**

```bash
git add src/taskpane/mailbox-adapter.ts tests/mailbox-adapter.test.ts
git commit -m "feat: add GraphAdapter and auto-detect Graph vs EWS capability in detectAdapter"
```

---

## Task 5: Create agent-loop.ts  ✅ DONE (commit c9071ff)

**Files:**
- Create: `src/taskpane/agent-loop.ts`
- Create: `tests/agent-loop.test.ts`

**Interfaces:**
- Consumes: `sendChat`, `Message`, `ToolDefinition`, `ChatResponse`, `AiError` from `ai-client.ts`; `MailboxAdapter`, `ListFilter`, `SearchOptions` from `mailbox-adapter.ts`; `AddinSettings` from `settings.ts`; `EmailContext` from `office-mail.ts`
- Produces: `EMAIL_TOOLS: ToolDefinition[]`, `buildSystemPrompt(adapter, emailContext): string`, `runAgentLoop(messages, adapter, settings, onToolStatus): Promise<string>`

- [ ] **Step 1: Write failing tests**

Create `tests/agent-loop.test.ts`:

```typescript
import { describe, it, expect, vi, beforeEach } from 'vitest';
import { runAgentLoop, buildSystemPrompt, EMAIL_TOOLS } from '../src/taskpane/agent-loop';
import type { Message, AddinSettings } from '../src/taskpane/ai-client';
import type { MailboxAdapter, EmailSummary } from '../src/taskpane/mailbox-adapter';
import type { EmailContext } from '../src/taskpane/office-mail';

vi.mock('../src/taskpane/ai-client', () => ({
  sendChat: vi.fn(),
  AiError: class AiError extends Error {
    constructor(msg: string) { super(msg); this.name = 'AiError'; }
  },
}));

import { sendChat } from '../src/taskpane/ai-client';

const SETTINGS: AddinSettings = {
  baseUrl: 'https://api.openai.com/v1',
  apiKey: 'sk-test',
  model: 'gpt-4o-mini',
};

const MOCK_SUMMARY: EmailSummary = {
  id: 'msg1',
  subject: 'Hello',
  from: 'alice@example.com',
  receivedAt: '2026-06-30T09:00:00Z',
  isRead: false,
  preview: 'Quick question',
};

function makeMockAdapter(overrides: Partial<MailboxAdapter> = {}): MailboxAdapter {
  return {
    type: 'officejs',
    listEmails: vi.fn().mockResolvedValue([MOCK_SUMMARY]),
    searchEmails: vi.fn().mockResolvedValue([MOCK_SUMMARY]),
    getEmailBody: vi.fn().mockResolvedValue('Full body of the email'),
    draftNewEmail: vi.fn().mockResolvedValue(undefined),
    replyToEmail: vi.fn().mockResolvedValue(undefined),
    ...overrides,
  };
}

const MESSAGES: Message[] = [{ role: 'user', content: 'What emails did I get today?' }];

describe('buildSystemPrompt', () => {
  it('BuildSystemPrompt_WithOfficeJsAdapter_IncludesLimitedAccessText', () => {
    const adapter = makeMockAdapter({ type: 'officejs' });
    const prompt = buildSystemPrompt(adapter, null);
    expect(prompt).toContain('Limited');
    expect(prompt).toContain('Today');
  });

  it('BuildSystemPrompt_WithGraphAdapter_IncludesFullAccessText', () => {
    const adapter = makeMockAdapter({ type: 'graph' });
    const prompt = buildSystemPrompt(adapter, null);
    expect(prompt).toContain('Full');
  });

  it('BuildSystemPrompt_WithEmailContext_IncludesEmailBlock', () => {
    const ctx: EmailContext = { subject: 'Q3 Budget', from: 'boss@corp.com', body: 'Review needed' };
    const adapter = makeMockAdapter();
    const prompt = buildSystemPrompt(adapter, ctx);
    expect(prompt).toContain('Q3 Budget');
    expect(prompt).toContain('boss@corp.com');
    expect(prompt).toContain('Review needed');
  });

  it('BuildSystemPrompt_WithNullContext_OmitsEmailBlock', () => {
    const prompt = buildSystemPrompt(makeMockAdapter(), null);
    expect(prompt).not.toContain('[CURRENT EMAIL]');
  });
});

describe('EMAIL_TOOLS', () => {
  it('EmailTools_ContainsFiveTools', () => {
    expect(EMAIL_TOOLS).toHaveLength(5);
    const names = EMAIL_TOOLS.map(t => t.function.name);
    expect(names).toContain('list_emails');
    expect(names).toContain('search_emails');
    expect(names).toContain('get_email_body');
    expect(names).toContain('draft_new_email');
    expect(names).toContain('reply_to_email');
  });
});

describe('runAgentLoop', () => {
  const onToolStatus = vi.fn();

  beforeEach(() => {
    vi.clearAllMocks();
  });

  it('RunAgentLoop_WhenLlmReturnsTextDirectly_ReturnsText', async () => {
    vi.mocked(sendChat).mockResolvedValue({ content: 'You have 3 emails today.', tool_calls: null });
    const adapter = makeMockAdapter();

    const result = await runAgentLoop(MESSAGES, adapter, SETTINGS, onToolStatus);

    expect(result).toBe('You have 3 emails today.');
    expect(sendChat).toHaveBeenCalledTimes(1);
  });

  it('RunAgentLoop_WhenLlmCallsListEmails_ExecutesToolAndLoopsBack', async () => {
    vi.mocked(sendChat)
      .mockResolvedValueOnce({
        content: null,
        tool_calls: [{ id: 'call_1', type: 'function', function: { name: 'list_emails', arguments: '{"filter":"today"}' } }],
      })
      .mockResolvedValueOnce({ content: 'You have 1 email today: Hello from Alice.', tool_calls: null });
    const adapter = makeMockAdapter();

    const result = await runAgentLoop(MESSAGES, adapter, SETTINGS, onToolStatus);

    expect(adapter.listEmails).toHaveBeenCalledWith('today', undefined);
    expect(sendChat).toHaveBeenCalledTimes(2);
    expect(result).toBe('You have 1 email today: Hello from Alice.');
    expect(onToolStatus).toHaveBeenCalledWith('Listing emails…');
  });

  it('RunAgentLoop_WhenLlmCallsSearchEmails_ExecutesToolWithOptions', async () => {
    vi.mocked(sendChat)
      .mockResolvedValueOnce({
        content: null,
        tool_calls: [{
          id: 'call_2',
          type: 'function',
          function: { name: 'search_emails', arguments: '{"query":"budget","date_from":"2026-06-01"}' },
        }],
      })
      .mockResolvedValueOnce({ content: 'Found 1 budget email.', tool_calls: null });
    const adapter = makeMockAdapter();

    await runAgentLoop(MESSAGES, adapter, SETTINGS, onToolStatus);

    expect(adapter.searchEmails).toHaveBeenCalledWith({
      query: 'budget',
      dateFrom: '2026-06-01',
      dateTo: undefined,
      from: undefined,
    });
  });

  it('RunAgentLoop_WhenLlmCallsGetEmailBody_FetchesBody', async () => {
    vi.mocked(sendChat)
      .mockResolvedValueOnce({
        content: null,
        tool_calls: [{ id: 'call_3', type: 'function', function: { name: 'get_email_body', arguments: '{"item_id":"msg1"}' } }],
      })
      .mockResolvedValueOnce({ content: 'Here is the email body.', tool_calls: null });
    const adapter = makeMockAdapter();

    await runAgentLoop(MESSAGES, adapter, SETTINGS, onToolStatus);

    expect(adapter.getEmailBody).toHaveBeenCalledWith('msg1');
  });

  it('RunAgentLoop_WhenLlmCallsDraftNewEmail_OpensDraftAndReturnsConfirmation', async () => {
    vi.mocked(sendChat)
      .mockResolvedValueOnce({
        content: null,
        tool_calls: [{ id: 'call_4', type: 'function', function: { name: 'draft_new_email', arguments: '{"to":"x@y.com","subject":"Hi","body":"Hello"}' } }],
      })
      .mockResolvedValueOnce({ content: 'Draft email opened.', tool_calls: null });
    const adapter = makeMockAdapter();

    await runAgentLoop(MESSAGES, adapter, SETTINGS, onToolStatus);

    expect(adapter.draftNewEmail).toHaveBeenCalledWith('x@y.com', 'Hi', 'Hello');
  });

  it('RunAgentLoop_WhenMaxIterationsReached_ReturnsTimeoutMessage', async () => {
    vi.mocked(sendChat).mockResolvedValue({
      content: null,
      tool_calls: [{ id: 'call_loop', type: 'function', function: { name: 'list_emails', arguments: '{"filter":"today"}' } }],
    });
    const adapter = makeMockAdapter();

    const result = await runAgentLoop(MESSAGES, adapter, SETTINGS, onToolStatus);

    expect(result).toContain("wasn't able to complete");
    expect(sendChat).toHaveBeenCalledTimes(6);
  });

  it('RunAgentLoop_WhenToolFails_AppendsErrorAndContinues', async () => {
    vi.mocked(sendChat)
      .mockResolvedValueOnce({
        content: null,
        tool_calls: [{ id: 'call_5', type: 'function', function: { name: 'list_emails', arguments: '{"filter":"today"}' } }],
      })
      .mockResolvedValueOnce({ content: 'Had a problem listing emails.', tool_calls: null });
    const adapter = makeMockAdapter({
      listEmails: vi.fn().mockRejectedValue(new Error('EWS timeout')),
    });

    const result = await runAgentLoop(MESSAGES, adapter, SETTINGS, onToolStatus);

    expect(result).toBe('Had a problem listing emails.');
    // Second sendChat call should include the tool error in messages
    const secondCallMessages = vi.mocked(sendChat).mock.calls[1][0] as Message[];
    const toolResult = secondCallMessages.find(m => m.role === 'tool');
    expect(toolResult?.content).toContain('Tool error: EWS timeout');
  });
});
```

- [ ] **Step 2: Run tests to confirm they fail**

```bash
npm run test -- tests/agent-loop.test.ts
```

Expected: all fail — module does not exist.

- [ ] **Step 3: Create src/taskpane/agent-loop.ts**

```typescript
import { sendChat } from "./ai-client";
import type { Message, ToolDefinition } from "./ai-client";
import type { MailboxAdapter, ListFilter, SearchOptions } from "./mailbox-adapter";
import type { AddinSettings } from "./settings";
import type { EmailContext } from "./office-mail";

export const EMAIL_TOOLS: ToolDefinition[] = [
  {
    type: "function",
    function: {
      name: "list_emails",
      description:
        "List emails by filter. Use 'today' for today's emails, 'unread' for unread emails, 'needs_reply' for recent unread emails that may need a response.",
      parameters: {
        type: "object",
        properties: {
          filter: {
            type: "string",
            enum: ["today", "unread", "needs_reply"],
            description: "Filter type",
          },
          folder: {
            type: "string",
            description: "Folder name. Defaults to Inbox.",
          },
        },
        required: ["filter"],
      },
    },
  },
  {
    type: "function",
    function: {
      name: "search_emails",
      description:
        "Search emails by keyword, date range, or sender. At least one parameter required.",
      parameters: {
        type: "object",
        properties: {
          query: { type: "string", description: "Full-text search query" },
          date_from: {
            type: "string",
            description: "Start date in ISO 8601 format (e.g. 2026-06-01)",
          },
          date_to: { type: "string", description: "End date in ISO 8601 format" },
          from: { type: "string", description: "Sender email address or name" },
        },
      },
    },
  },
  {
    type: "function",
    function: {
      name: "get_email_body",
      description:
        "Fetch the full body text of a specific email. Use the id from list_emails or search_emails results. Call this before summarizing an email's content.",
      parameters: {
        type: "object",
        properties: {
          item_id: {
            type: "string",
            description: "Email item ID from list_emails or search_emails",
          },
        },
        required: ["item_id"],
      },
    },
  },
  {
    type: "function",
    function: {
      name: "draft_new_email",
      description: "Open a compose window pre-filled with recipient, subject, and body.",
      parameters: {
        type: "object",
        properties: {
          to: { type: "string", description: "Recipient email address" },
          subject: { type: "string", description: "Email subject" },
          body: { type: "string", description: "Email body text" },
        },
        required: ["to", "subject", "body"],
      },
    },
  },
  {
    type: "function",
    function: {
      name: "reply_to_email",
      description: "Open a reply compose window for an email, pre-filled with body text.",
      parameters: {
        type: "object",
        properties: {
          item_id: { type: "string", description: "Email item ID to reply to" },
          body: { type: "string", description: "Reply body text" },
        },
        required: ["item_id", "body"],
      },
    },
  },
];

const TOOL_STATUS_LABELS: Record<string, string> = {
  list_emails: "Listing emails…",
  search_emails: "Searching emails…",
  get_email_body: "Fetching email content…",
  draft_new_email: "Opening compose window…",
  reply_to_email: "Opening reply window…",
};

const MAX_ITERATIONS = 6;

export function buildSystemPrompt(
  adapter: MailboxAdapter,
  emailContext: EmailContext | null
): string {
  const today = new Date().toISOString().split("T")[0];
  const accessDescription =
    adapter.type === "graph"
      ? "Full (Graph API — full mailbox access, cross-folder search, unlimited history)"
      : "Limited (Office.js/EWS — inbox only, max 50 items, basic search). Inform the user when a request exceeds this scope.";

  const emailBlock = emailContext
    ? `\n\n[CURRENT EMAIL]\nSubject: ${emailContext.subject}\nFrom: ${emailContext.from}\n---\n${emailContext.body}\n[/CURRENT EMAIL]`
    : "";

  return `You are an AI email assistant running inside Microsoft Outlook.
Use tools to retrieve information before answering — do not guess or fabricate email content or names.
When summarizing multiple emails, call get_email_body for each one before summarizing.

Mailbox access level: ${accessDescription}

Today's date: ${today}.${emailBlock}`;
}

async function executeTool(
  name: string,
  args: Record<string, unknown>,
  adapter: MailboxAdapter
): Promise<string> {
  try {
    switch (name) {
      case "list_emails": {
        const items = await adapter.listEmails(
          args.filter as ListFilter,
          args.folder as string | undefined
        );
        return JSON.stringify(items);
      }
      case "search_emails": {
        const items = await adapter.searchEmails({
          query: args.query as string | undefined,
          dateFrom: args.date_from as string | undefined,
          dateTo: args.date_to as string | undefined,
          from: args.from as string | undefined,
        } as SearchOptions);
        return JSON.stringify(items);
      }
      case "get_email_body":
        return await adapter.getEmailBody(args.item_id as string);
      case "draft_new_email":
        await adapter.draftNewEmail(
          args.to as string,
          args.subject as string,
          args.body as string
        );
        return "Compose window opened successfully.";
      case "reply_to_email":
        await adapter.replyToEmail(args.item_id as string, args.body as string);
        return "Reply compose window opened successfully.";
      default:
        return `Unknown tool: ${name}`;
    }
  } catch (error) {
    return `Tool error: ${error instanceof Error ? error.message : String(error)}`;
  }
}

export async function runAgentLoop(
  messages: Message[],
  adapter: MailboxAdapter,
  settings: AddinSettings,
  onToolStatus: (label: string) => void
): Promise<string> {
  const loopMessages = [...messages];

  for (let i = 0; i < MAX_ITERATIONS; i++) {
    const response = await sendChat(loopMessages, EMAIL_TOOLS, settings);

    if (!response.tool_calls || response.tool_calls.length === 0) {
      return response.content ?? "No response received.";
    }

    loopMessages.push({
      role: "assistant",
      content: response.content ?? "",
      tool_calls: response.tool_calls,
    });

    for (const toolCall of response.tool_calls) {
      const toolName = toolCall.function.name;
      onToolStatus(TOOL_STATUS_LABELS[toolName] ?? `Running ${toolName}…`);

      const args = JSON.parse(toolCall.function.arguments) as Record<string, unknown>;
      const result = await executeTool(toolName, args, adapter);

      loopMessages.push({
        role: "tool",
        content: result,
        tool_call_id: toolCall.id,
        name: toolName,
      });
    }
  }

  return "I wasn't able to complete that request within the allowed steps. Please try a more specific prompt.";
}
```

- [ ] **Step 4: Run tests to confirm they pass**

```bash
npm run test -- tests/agent-loop.test.ts
```

Expected: all tests PASS.

- [ ] **Step 5: Full test suite + type-check**

```bash
npm run test && npx tsc --noEmit
```

Expected: all pass; zero errors.

- [ ] **Step 6: Commit**

```bash
git add src/taskpane/agent-loop.ts tests/agent-loop.test.ts
git commit -m "feat: add agent loop with tool execution, system prompt builder, and max-iteration guard"
```

---

## Task 6: Create ChatMessage component  ✅ DONE (commit 310bb10)

**Files:**
- Create: `src/taskpane/components/ChatMessage.tsx`
- Create: `tests/components/ChatMessage.test.tsx`

**Interfaces:**
- Produces: `ChatMessage({ role, content, isTyping?, isToolStatus? })`

- [ ] **Step 1: Write failing tests**

Create `tests/components/ChatMessage.test.tsx`:

```typescript
import React from 'react';
import { describe, it, expect } from 'vitest';
import { render, screen } from '@testing-library/react';
import { FluentProvider, webLightTheme } from '@fluentui/react-components';
import { ChatMessage } from '../../src/taskpane/components/ChatMessage';

function wrap(ui: React.ReactElement) {
  return render(<FluentProvider theme={webLightTheme}>{ui}</FluentProvider>);
}

describe('ChatMessage', () => {
  it('ChatMessage_UserRole_RendersContent', () => {
    wrap(<ChatMessage role="user" content="Hello AI" />);
    expect(screen.queryByText('Hello AI')).not.toBeNull();
  });

  it('ChatMessage_AssistantRole_RendersContent', () => {
    wrap(<ChatMessage role="assistant" content="How can I help?" />);
    expect(screen.queryByText('How can I help?')).not.toBeNull();
  });

  it('ChatMessage_IsTypingTrue_RendersTypingIndicatorNotContent', () => {
    wrap(<ChatMessage role="assistant" content="" isTyping />);
    expect(screen.queryByText('')).toBeNull();
    expect(screen.queryByTestId('typing-indicator')).not.toBeNull();
  });

  it('ChatMessage_IsToolStatus_RendersContentWithToolStatusStyle', () => {
    wrap(<ChatMessage role="assistant" content="Searching emails…" isToolStatus />);
    expect(screen.queryByText('Searching emails…')).not.toBeNull();
    const el = screen.getByText('Searching emails…');
    expect(el.style.fontStyle).toBe('italic');
  });
});
```

- [ ] **Step 2: Run tests to confirm they fail**

```bash
npm run test -- tests/components/ChatMessage.test.tsx
```

Expected: all fail — component does not exist.

- [ ] **Step 3: Create src/taskpane/components/ChatMessage.tsx**

```typescript
import React from "react";
import { Text } from "@fluentui/react-components";

interface ChatMessageProps {
  role: "user" | "assistant";
  content: string;
  isTyping?: boolean;
  isToolStatus?: boolean;
}

export function ChatMessage({ role, content, isTyping, isToolStatus }: ChatMessageProps) {
  const isUser = role === "user";

  const bubbleStyle: React.CSSProperties = {
    maxWidth: "85%",
    padding: "8px 12px",
    borderRadius: 12,
    whiteSpace: "pre-wrap",
    wordBreak: "break-word",
    backgroundColor: isUser ? "#0078d4" : isToolStatus ? "transparent" : "#f3f2f1",
    color: isUser ? "#ffffff" : "#323130",
    alignSelf: isUser ? "flex-end" : "flex-start",
    fontStyle: isToolStatus ? "italic" : "normal",
    fontSize: isToolStatus ? 12 : 14,
  };

  if (isTyping) {
    return (
      <div style={{ alignSelf: "flex-start" }}>
        <div data-testid="typing-indicator" style={{ ...bubbleStyle, display: "flex", gap: 4, alignItems: "center" }}>
          {[0, 1, 2].map(i => (
            <span
              key={i}
              style={{
                width: 6,
                height: 6,
                borderRadius: "50%",
                backgroundColor: "#605e5c",
                display: "inline-block",
                animation: `bounce 1.2s ease-in-out ${i * 0.2}s infinite`,
              }}
            />
          ))}
        </div>
      </div>
    );
  }

  return (
    <div style={{ alignSelf: isUser ? "flex-end" : "flex-start" }}>
      <div style={bubbleStyle}>
        <Text style={{ whiteSpace: "pre-wrap", color: "inherit", fontStyle: "inherit", fontSize: "inherit" }}>
          {content}
        </Text>
      </div>
    </div>
  );
}
```

- [ ] **Step 4: Run tests**

```bash
npm run test -- tests/components/ChatMessage.test.tsx
```

Expected: all PASS.

- [ ] **Step 5: Commit**

```bash
git add src/taskpane/components/ChatMessage.tsx tests/components/ChatMessage.test.tsx
git commit -m "feat: add ChatMessage component with user/assistant/typing/tool-status variants"
```

---

## Task 7: Create QuickActions component  ✅ DONE (commit ffd1b21)

**Files:**
- Create: `src/taskpane/components/QuickActions.tsx`
- Create: `tests/components/QuickActions.test.tsx`

**Interfaces:**
- Produces: `QuickActions({ emailContext, onAction, disabled })`

- [ ] **Step 1: Write failing tests**

Create `tests/components/QuickActions.test.tsx`:

```typescript
import React from 'react';
import { describe, it, expect, vi } from 'vitest';
import { render, screen, fireEvent } from '@testing-library/react';
import { FluentProvider, webLightTheme } from '@fluentui/react-components';
import { QuickActions } from '../../src/taskpane/components/QuickActions';
import type { EmailContext } from '../../src/taskpane/office-mail';

const EMAIL_CTX: EmailContext = { subject: 'Q3 Budget', from: 'boss@corp.com', body: 'Review this.' };

function wrap(ui: React.ReactElement) {
  return render(<FluentProvider theme={webLightTheme}>{ui}</FluentProvider>);
}

describe('QuickActions', () => {
  it('QuickActions_WithEmailContext_RendersAllFourChips', () => {
    wrap(<QuickActions emailContext={EMAIL_CTX} onAction={vi.fn()} disabled={false} />);
    expect(screen.queryByRole('button', { name: /summarize/i })).not.toBeNull();
    expect(screen.queryByRole('button', { name: /draft reply/i })).not.toBeNull();
    expect(screen.queryByRole('button', { name: /suggest folder/i })).not.toBeNull();
    expect(screen.queryByRole('button', { name: /suggest tags/i })).not.toBeNull();
  });

  it('QuickActions_WithNullEmailContext_AllChipsDisabled', () => {
    wrap(<QuickActions emailContext={null} onAction={vi.fn()} disabled={false} />);
    const buttons = screen.getAllByRole('button');
    buttons.forEach(btn => expect(btn).toBeDisabled());
  });

  it('QuickActions_WhenSummarizeClicked_CallsOnActionWithSummarizePrompt', () => {
    const onAction = vi.fn();
    wrap(<QuickActions emailContext={EMAIL_CTX} onAction={onAction} disabled={false} />);
    fireEvent.click(screen.getByRole('button', { name: /summarize/i }));
    expect(onAction).toHaveBeenCalledWith(
      'Please summarize the current email in concise bullet points.'
    );
  });

  it('QuickActions_WhenDraftReplyClicked_CallsOnActionWithDraftPrompt', () => {
    const onAction = vi.fn();
    wrap(<QuickActions emailContext={EMAIL_CTX} onAction={onAction} disabled={false} />);
    fireEvent.click(screen.getByRole('button', { name: /draft reply/i }));
    expect(onAction).toHaveBeenCalledWith(
      'Please draft a professional reply to this email.'
    );
  });

  it('QuickActions_WhenDisabledPropTrue_AllChipsDisabled', () => {
    wrap(<QuickActions emailContext={EMAIL_CTX} onAction={vi.fn()} disabled={true} />);
    const buttons = screen.getAllByRole('button');
    buttons.forEach(btn => expect(btn).toBeDisabled());
  });
});
```

- [ ] **Step 2: Run tests to confirm they fail**

```bash
npm run test -- tests/components/QuickActions.test.tsx
```

Expected: all fail — component does not exist.

- [ ] **Step 3: Create src/taskpane/components/QuickActions.tsx**

```typescript
import React from "react";
import { Button, Tooltip } from "@fluentui/react-components";
import type { EmailContext } from "../office-mail";

interface QuickActionsProps {
  emailContext: EmailContext | null;
  onAction: (prompt: string) => void;
  disabled: boolean;
}

const ACTIONS = [
  {
    label: "Summarize",
    prompt: "Please summarize the current email in concise bullet points.",
  },
  {
    label: "Draft Reply",
    prompt: "Please draft a professional reply to this email.",
  },
  {
    label: "Suggest Folder",
    prompt: "Based on this email, which folder should it be filed in and why?",
  },
  {
    label: "Suggest Tags",
    prompt: "What categories or tags would be appropriate for this email?",
  },
];

export function QuickActions({ emailContext, onAction, disabled }: QuickActionsProps) {
  const hasContext = emailContext !== null;
  const isDisabled = disabled || !hasContext;

  return (
    <div style={{ display: "flex", flexWrap: "wrap", gap: 4 }}>
      {ACTIONS.map(({ label, prompt }) => (
        <Tooltip
          key={label}
          content={hasContext ? label : "Open an email first"}
          relationship="label"
        >
          <Button
            appearance="outline"
            size="small"
            disabled={isDisabled}
            onClick={() => onAction(prompt)}
          >
            {label}
          </Button>
        </Tooltip>
      ))}
    </div>
  );
}
```

- [ ] **Step 4: Run tests**

```bash
npm run test -- tests/components/QuickActions.test.tsx
```

Expected: all PASS.

- [ ] **Step 5: Commit**

```bash
git add src/taskpane/components/QuickActions.tsx tests/components/QuickActions.test.tsx
git commit -m "feat: add QuickActions component with 4 chips disabled when no email context"
```

---

## Task 8: Create ChatPanel component  ✅ DONE (commit 4dd6ee6)

**Files:**
- Create: `src/taskpane/components/ChatPanel.tsx`
- Create: `tests/components/ChatPanel.test.tsx`

**Interfaces:**
- Consumes: `ChatMessage`, `QuickActions`, `getEmailContext`, `detectAdapter`, `runAgentLoop`, `buildSystemPrompt`, `loadSettings`, `AiError`, `SettingsPanel`
- Produces: `ChatPanel({ onSettings })`

- [ ] **Step 1: Write failing tests**

Create `tests/components/ChatPanel.test.tsx`:

```typescript
import React from 'react';
import { describe, it, expect, vi, beforeEach } from 'vitest';
import { render, screen, fireEvent, waitFor } from '@testing-library/react';
import { FluentProvider, webLightTheme } from '@fluentui/react-components';
import { ChatPanel } from '../../src/taskpane/components/ChatPanel';

vi.mock('../../src/taskpane/office-mail', () => ({
  getEmailContext: vi.fn().mockResolvedValue(null),
}));

vi.mock('../../src/taskpane/mailbox-adapter', () => ({
  detectAdapter: vi.fn().mockResolvedValue({ type: 'officejs' }),
}));

vi.mock('../../src/taskpane/agent-loop', () => ({
  runAgentLoop: vi.fn().mockResolvedValue('Here is your answer.'),
  buildSystemPrompt: vi.fn().mockReturnValue('System prompt'),
  EMAIL_TOOLS: [],
}));

vi.mock('../../src/taskpane/settings', () => ({
  loadSettings: vi.fn().mockReturnValue({
    baseUrl: 'https://api.openai.com/v1',
    apiKey: 'sk-test',
    model: 'gpt-4o-mini',
  }),
}));

import { getEmailContext } from '../../src/taskpane/office-mail';
import { runAgentLoop } from '../../src/taskpane/agent-loop';
import { loadSettings } from '../../src/taskpane/settings';

function wrap(ui: React.ReactElement) {
  return render(<FluentProvider theme={webLightTheme}>{ui}</FluentProvider>);
}

describe('ChatPanel', () => {
  const onSettings = vi.fn();

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(getEmailContext).mockResolvedValue(null);
    vi.mocked(runAgentLoop).mockResolvedValue('Here is your answer.');
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: 'https://api.openai.com/v1',
      apiKey: 'sk-test',
      model: 'gpt-4o-mini',
    });
  });

  it('ChatPanel_OnMount_ShowsAccessBadge', async () => {
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => expect(screen.queryByText(/access/i)).not.toBeNull());
  });

  it('ChatPanel_WhenUserSendsMessage_AppendsUserAndAssistantBubbles', async () => {
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole('textbox') !== null);

    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Show me today emails' } });
    fireEvent.click(screen.getByRole('button', { name: /send/i }));

    await waitFor(() => expect(screen.queryByText('Here is your answer.')).not.toBeNull());
    expect(screen.queryByText('Show me today emails')).not.toBeNull();
  });

  it('ChatPanel_WhenClearButtonClicked_ResetsMessages', async () => {
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole('textbox') !== null);

    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Hello' } });
    fireEvent.click(screen.getByRole('button', { name: /send/i }));
    await waitFor(() => screen.queryByText('Here is your answer.') !== null);

    fireEvent.click(screen.getByRole('button', { name: /clear/i }));
    expect(screen.queryByText('Here is your answer.')).toBeNull();
    expect(screen.queryByText('Hello')).toBeNull();
  });

  it('ChatPanel_WhenApiKeyMissing_CallsOnSettings', async () => {
    vi.mocked(loadSettings).mockReturnValue({ baseUrl: '', apiKey: '', model: '' });
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole('textbox') !== null);

    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Hello' } });
    fireEvent.click(screen.getByRole('button', { name: /send/i }));

    await waitFor(() => expect(onSettings).toHaveBeenCalled());
    expect(runAgentLoop).not.toHaveBeenCalled();
  });

  it('ChatPanel_WithEmailContext_ShowsContextPill', async () => {
    vi.mocked(getEmailContext).mockResolvedValue({
      subject: 'Q3 Budget Review',
      from: 'boss@corp.com',
      body: 'Please review.',
    });
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => expect(screen.queryByText(/Q3 Budget Review/)).not.toBeNull());
  });

  it('ChatPanel_WhenAgentLoopFails_ShowsErrorMessage', async () => {
    vi.mocked(runAgentLoop).mockRejectedValue(new Error('Network error'));
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole('textbox') !== null);

    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Hello' } });
    fireEvent.click(screen.getByRole('button', { name: /send/i }));

    await waitFor(() => expect(screen.queryByText(/something went wrong/i)).not.toBeNull());
  });
});
```

- [ ] **Step 2: Run tests to confirm they fail**

```bash
npm run test -- tests/components/ChatPanel.test.tsx
```

Expected: all fail — component does not exist.

- [ ] **Step 3: Create src/taskpane/components/ChatPanel.tsx**

```typescript
import React, { useState, useEffect, useRef } from "react";
import { Button, Text, Tooltip, Badge } from "@fluentui/react-components";
import { Settings24Regular } from "@fluentui/react-icons";
import { ChatMessage } from "./ChatMessage";
import { QuickActions } from "./QuickActions";
import { getEmailContext } from "../office-mail";
import { detectAdapter } from "../mailbox-adapter";
import { runAgentLoop, buildSystemPrompt } from "../agent-loop";
import { loadSettings } from "../settings";
import { AiError } from "../ai-client";
import type { EmailContext } from "../office-mail";
import type { MailboxAdapter } from "../mailbox-adapter";
import type { Message } from "../ai-client";

interface ChatPanelProps {
  onSettings: () => void;
}

interface DisplayMessage {
  role: "user" | "assistant";
  content: string;
  isToolStatus?: boolean;
  isTyping?: boolean;
}

export function ChatPanel({ onSettings }: ChatPanelProps) {
  const [messages, setMessages] = useState<Message[]>([]);
  const [displayMessages, setDisplayMessages] = useState<DisplayMessage[]>([]);
  const [input, setInput] = useState("");
  const [isLoading, setIsLoading] = useState(false);
  const [emailContext, setEmailContext] = useState<EmailContext | null>(null);
  const [adapter, setAdapter] = useState<MailboxAdapter | null>(null);
  const [toolStatus, setToolStatus] = useState<string | null>(null);
  const messagesEndRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    void Promise.all([detectAdapter(), getEmailContext()]).then(([det, ctx]) => {
      setAdapter(det);
      setEmailContext(ctx);
    });
  }, []);

  useEffect(() => {
    messagesEndRef.current?.scrollIntoView({ behavior: "smooth" });
  }, [displayMessages, isLoading]);

  async function handleSend(userText: string) {
    if (!userText.trim() || isLoading || !adapter) return;

    const settings = loadSettings();
    if (!settings.apiKey) {
      onSettings();
      return;
    }

    const userMessage: Message = { role: "user", content: userText };
    const systemMessage: Message = {
      role: "system",
      content: buildSystemPrompt(adapter, emailContext),
    };

    setMessages(prev => [...prev, userMessage]);
    setDisplayMessages(prev => [...prev, { role: "user", content: userText }]);
    setInput("");
    setIsLoading(true);
    setToolStatus(null);

    try {
      const history: Message[] = [systemMessage, ...messages, userMessage];
      const reply = await runAgentLoop(history, adapter, settings, label => {
        setToolStatus(label);
      });
      setMessages(prev => [...prev, { role: "assistant", content: reply }]);
      setDisplayMessages(prev => [...prev, { role: "assistant", content: reply }]);
    } catch (error) {
      const errorText =
        error instanceof AiError
          ? `Something went wrong: ${error.message}`
          : "Something went wrong. Please try again.";
      setMessages(prev => [...prev, { role: "assistant", content: errorText }]);
      setDisplayMessages(prev => [...prev, { role: "assistant", content: errorText }]);
    } finally {
      setIsLoading(false);
      setToolStatus(null);
    }
  }

  function clearChat() {
    setMessages([]);
    setDisplayMessages([]);
    setToolStatus(null);
  }

  return (
    <div style={{ display: "flex", flexDirection: "column", height: "100vh", fontFamily: "Segoe UI, sans-serif" }}>
      {/* Header */}
      <div
        style={{
          display: "flex",
          alignItems: "center",
          justifyContent: "space-between",
          padding: "8px 12px",
          borderBottom: "1px solid #e0e0e0",
          flexShrink: 0,
        }}
      >
        <Text weight="semibold" size={400}>
          AI Assistant
        </Text>
        <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
          {adapter && (
            <Badge color={adapter.type === "graph" ? "success" : "warning"} size="small">
              {adapter.type === "graph" ? "Full access" : "Limited access"}
            </Badge>
          )}
          <Tooltip content="Settings" relationship="label">
            <Button
              appearance="subtle"
              icon={<Settings24Regular />}
              onClick={onSettings}
              aria-label="Settings"
            />
          </Tooltip>
          <Tooltip content="Clear chat" relationship="label">
            <Button
              appearance="subtle"
              onClick={clearChat}
              aria-label="Clear chat"
            >
              ✕
            </Button>
          </Tooltip>
        </div>
      </div>

      {/* Context pill */}
      {emailContext && (
        <div
          style={{
            padding: "4px 12px",
            background: "#f3f2f1",
            borderBottom: "1px solid #e0e0e0",
            display: "flex",
            alignItems: "center",
            gap: 6,
            flexShrink: 0,
          }}
        >
          <Text size={100} style={{ opacity: 0.7 }}>📧</Text>
          <Text size={100} truncate style={{ opacity: 0.7 }}>
            {emailContext.subject}
          </Text>
        </div>
      )}

      {/* Message list */}
      <div
        style={{
          flex: 1,
          overflow: "auto",
          padding: "12px",
          display: "flex",
          flexDirection: "column",
          gap: 8,
        }}
      >
        {displayMessages.map((m, i) => (
          <ChatMessage
            key={i}
            role={m.role}
            content={m.content}
            isToolStatus={m.isToolStatus}
          />
        ))}
        {toolStatus && (
          <ChatMessage role="assistant" content={toolStatus} isToolStatus />
        )}
        {isLoading && !toolStatus && (
          <ChatMessage role="assistant" content="" isTyping />
        )}
        <div ref={messagesEndRef} />
      </div>

      {/* Input area */}
      <div
        style={{
          padding: "8px 12px",
          borderTop: "1px solid #e0e0e0",
          flexShrink: 0,
          display: "flex",
          flexDirection: "column",
          gap: 8,
        }}
      >
        <QuickActions
          emailContext={emailContext}
          onAction={prompt => void handleSend(prompt)}
          disabled={isLoading || !adapter}
        />
        <div style={{ display: "flex", gap: 8 }}>
          <textarea
            role="textbox"
            value={input}
            onChange={e => setInput(e.target.value)}
            onKeyDown={e => {
              if (e.key === "Enter" && !e.shiftKey) {
                e.preventDefault();
                void handleSend(input);
              }
            }}
            placeholder="Ask anything about your emails…"
            disabled={isLoading || !adapter}
            rows={2}
            style={{
              flex: 1,
              resize: "none",
              padding: "6px 8px",
              borderRadius: 4,
              border: "1px solid #d0d0d0",
              fontFamily: "inherit",
              fontSize: 14,
            }}
          />
          <Button
            appearance="primary"
            onClick={() => void handleSend(input)}
            disabled={isLoading || !adapter || !input.trim()}
            aria-label="Send"
          >
            Send
          </Button>
        </div>
      </div>
    </div>
  );
}
```

- [ ] **Step 4: Run tests**

```bash
npm run test -- tests/components/ChatPanel.test.tsx
```

Expected: all PASS.

- [ ] **Step 5: Full test suite + type-check**

```bash
npm run test && npx tsc --noEmit
```

Expected: all pass; zero errors.

- [ ] **Step 6: Commit**

```bash
git add src/taskpane/components/ChatPanel.tsx tests/components/ChatPanel.test.tsx
git commit -m "feat: add ChatPanel with agentic loop integration, context pill, quick actions, and clear"
```

---

## Task 9: Update App.tsx + delete old tab components and their tests  ✅ DONE (commit 7cc96d0)

**Files:**
- Modify: `src/taskpane/App.tsx`
- Delete: `src/taskpane/components/TabBar.tsx`
- Delete: `src/taskpane/components/SummarizeTab.tsx`
- Delete: `src/taskpane/components/DraftTab.tsx`
- Delete: `src/taskpane/components/SortTab.tsx`
- Delete: `src/taskpane/components/CategoriesTab.tsx`
- Delete: `tests/components/CategoriesTab.test.tsx`
- Delete: `tests/components/DraftTab.test.tsx`

**Interfaces:**
- Consumes: `ChatPanel`, `SettingsPanel` from existing file
- Produces: simplified `App` component

- [ ] **Step 1: Replace App.tsx**

```typescript
import React, { useState } from "react";
import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { ChatPanel } from "./components/ChatPanel";
import { SettingsPanel } from "./components/SettingsPanel";

export function App() {
  const [showSettings, setShowSettings] = useState(false);

  return (
    <FluentProvider theme={webLightTheme}>
      {showSettings ? (
        <SettingsPanel
          onSave={() => setShowSettings(false)}
          onClose={() => setShowSettings(false)}
        />
      ) : (
        <ChatPanel onSettings={() => setShowSettings(true)} />
      )}
    </FluentProvider>
  );
}
```

- [ ] **Step 2: Delete old components and their tests**

```bash
rm src/taskpane/components/TabBar.tsx \
   src/taskpane/components/SummarizeTab.tsx \
   src/taskpane/components/DraftTab.tsx \
   src/taskpane/components/SortTab.tsx \
   src/taskpane/components/CategoriesTab.tsx \
   tests/components/CategoriesTab.test.tsx \
   tests/components/DraftTab.test.tsx
```

- [ ] **Step 3: Run full test suite and type-check**

```bash
npm run test && npx tsc --noEmit
```

Expected: all tests pass (no references to deleted components remain); zero type errors. If `SummarizeTab.test.tsx` or `SortTab.test.tsx` exist in `tests/components/`, delete them too before running.

- [ ] **Step 4: Commit**

```bash
git add -A
git commit -m "feat: simplify App.tsx to ChatPanel + settings toggle; remove legacy tab components"
```

---

## Task 10: Update manifest.json — app bar + mail read context  ✅ DONE (commit 061d773)

**Files:**
- Modify: `manifest.json`

- [ ] **Step 1: Add staticTabs for app bar**

Open `manifest.json`. Add the following key at the top level of the JSON object (after `"validDomains"`):

```json
"staticTabs": [
  {
    "entityId": "aiAssistantChat",
    "name": "AI Assistant",
    "contentUrl": "https://localhost:3000/taskpane.html",
    "websiteUrl": "https://localhost:3000/taskpane.html",
    "scopes": ["personal"]
  }
]
```

- [ ] **Step 2: Add mailRead to ribbon contexts and update button labels**

In `manifest.json`, inside `extensions[0].ribbons[0]`:

Change:
```json
"contexts": ["mailCompose"]
```
To:
```json
"contexts": ["mailCompose", "mailRead"]
```

Inside `extensions[0].ribbons[0].tabs[0].groups[0].controls[0]` (the `msgComposeOpenPaneButton`):

Change:
```json
"label": "Show Task Pane"
```
To:
```json
"label": "Open AI Assistant"
```

Also update the `supertip.title` and `supertip.description` for that button:
```json
"supertip": {
  "title": "Open AI Assistant",
  "description": "Opens the AI Assistant chat panel."
}
```

- [ ] **Step 3: Validate manifest**

```bash
npm run validate
```

Expected: `Manifest is valid.` — if `staticTabs` causes a validation warning for the current schema version, check the office-addin-manifest tool's output and adjust placement per its guidance. The `staticTabs` placement (top-level vs inside `extensions`) may need to be confirmed against the Teams unified manifest v1.17 schema at implementation time.

- [ ] **Step 4: Run full suite**

```bash
npm run test && npx tsc --noEmit && npm run lint
```

Expected: all pass.

- [ ] **Step 5: Commit**

```bash
git add manifest.json
git commit -m "feat: add staticTabs app bar entry and mailRead ribbon context to manifest"
```

---

## Self-Review

**Spec coverage:**

| Spec requirement | Task |
|-----------------|------|
| App bar icon via staticTabs | Task 10 |
| Chat-first UI replaces tabs | Tasks 6, 7, 8, 9 |
| Quick action chips | Task 7 |
| Agentic tool-calling loop | Task 5 |
| Multi-turn ai-client | Task 1 |
| `getEmailContext()` | Task 2 |
| MailboxAdapter interface | Task 3 |
| OfficeJsAdapter + EWS | Task 3 |
| GraphAdapter | Task 4 |
| detectAdapter() with fallback | Tasks 3, 4 |
| Access badge (Full/Limited) | Task 8 |
| Context pill for current email | Task 8 |
| Clear chat | Task 8 |
| mailRead ribbon context | Task 10 |
| Max-iteration guard | Task 5 |
| Tool status lines during loop | Tasks 5, 8 |
| Settings auto-open on missing key | Task 8 |
| Error messages on AI failure | Task 8 |

**No gaps found.**

**Type consistency verified:** `Message`, `ToolCall`, `ToolDefinition`, `ChatResponse`, `EmailSummary`, `EmailContext`, `MailboxAdapter`, `AddinSettings` — all names consistent across Tasks 1–8.
