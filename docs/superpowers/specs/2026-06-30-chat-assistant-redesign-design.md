# Design: AI Agent Chat Assistant with App Bar Presence

**Date:** 2026-06-30
**Status:** Approved

---

## Overview

Redesign the Outlook add-in from a tab-based action panel into a persistent, context-aware **AI agent** — modelled on Microsoft Copilot. The add-in gains an app bar icon (always visible in Outlook's left navigation rail), replaces the 4 tab components with a conversational chat interface augmented by quick action chips, and runs a proper agentic tool-calling loop with access to the user's full mailbox.

Phase 2 (not implemented here) extends the agent with calendar capabilities.

---

## Goals

- Surface the add-in as a first-class app in Outlook's left navigation (app bar icon via `staticTabs`)
- Replace tab-based UX with a chat-first LLM interface + quick action chips
- Implement a real agentic loop: LLM decides which mailbox tools to call, executes them, reasons across results, then replies
- Support independent use (no email selected) and contextual use (email active — injected automatically)
- Graceful degradation: Office.js adapter as baseline for all users; Graph API adapter as progressive enhancement for users with Graph access

---

## Architecture

### Layers of change

**1. Manifest (`manifest.json`)**
- Add `staticTabs` entry → add-in appears in Outlook's left app bar
- Add `mailRead` to ribbon `contexts` (currently `mailCompose` only) → button appears when reading emails too
- Update ribbon button label to "Open AI Assistant"

**2. New modules**
- `src/taskpane/mailbox-adapter.ts` — `MailboxAdapter` interface + `OfficeJsAdapter` + `GraphAdapter` + `detectAdapter()`
- `src/taskpane/agent-loop.ts` — agentic loop: sends messages, handles tool calls, feeds results back, enforces max-iteration safeguard

**3. Modified modules**
- `src/taskpane/ai-client.ts` — extend to multi-turn + tool calling (function calling via OpenAI-compatible API)
- `src/taskpane/office-mail.ts` — add `getEmailContext()` for current item; move mailbox list/search operations to `mailbox-adapter.ts`
- `src/taskpane/App.tsx` — simplified: `<ChatPanel>` + settings toggle; no tab state

**4. New components**
- `src/taskpane/components/ChatPanel.tsx` — main container (context pill + message list + input area)
- `src/taskpane/components/ChatMessage.tsx` — single message bubble (user / assistant / tool-status / typing)
- `src/taskpane/components/QuickActions.tsx` — 4 chip buttons that inject pre-written prompts

**5. Deleted**
- `src/taskpane/components/TabBar.tsx`
- `src/taskpane/components/SummarizeTab.tsx`
- `src/taskpane/components/DraftTab.tsx`
- `src/taskpane/components/SortTab.tsx`
- `src/taskpane/components/CategoriesTab.tsx`

---

## Component Design

### `ChatPanel`

Three vertically stacked areas:

```
┌─────────────────────────────────┐
│ AI Assistant    [●Full] ⚙  🗑   │  ← header: access badge + gear + clear
├─────────────────────────────────┤
│ 📧 Re: Q3 Budget Review         │  ← context pill (hidden when no email)
├─────────────────────────────────┤
│                                 │
│   [Assistant bubble]            │
│   ↳ Searching emails…           │  ← optional tool-status line (collapsed)
│              [User bubble]      │
│   [Assistant bubble]            │
│   [···]                         │  ← typing indicator
│                                 │
├─────────────────────────────────┤
│ Summarize  Draft  Folder  Tags  │  ← quick action chips
│ ┌───────────────────────┐ [→]  │  ← text input + send
└─────────────────────────────────┘
```

- **Access badge** — "Full access" (Graph) or "Limited access" (Office.js); informs user what the agent can reach
- **Context pill** — shown when `EmailContext` is non-null; displays email subject; informational only
- **Message list** — flex column, auto-scrolls to bottom on new message
- **Tool-status lines** — optional collapsed lines during agent loop ("Searching emails…", "Fetching 3 emails…"); become static text once the loop completes
- **Typing indicator** — animated three-dot component while `isLoading === true`
- **Quick action chips** — disabled with tooltip "Open an email first" when no email context (Summarize, Tags); always enabled (Draft, Folder)
- **Input** — Enter sends, Shift+Enter inserts newline; disabled while agent is running
- **Clear chat** — resets message history to `[]`; preserves email context and adapter

### `ChatMessage`

Props: `role: 'user' | 'assistant' | 'tool-status'`, `content: string`, `isTyping?: boolean`

- User: right-aligned, accent background
- Assistant: left-aligned, neutral subtle background
- Tool-status: left-aligned, muted italic text ("Searching emails…")
- Typing: left-aligned, animated dots
- Content rendered as plain text; newlines preserved via `white-space: pre-wrap`; no `innerHTML`

### `QuickActions`

| Chip | Enabled without email? | Injected prompt |
|------|----------------------|----------------|
| Summarize | No | "Please summarize the current email in concise bullet points." |
| Draft Reply | No | "Please draft a professional reply to this email." |
| Suggest Folder | No | "Based on this email, which folder should it be filed in and why?" |
| Suggest Tags | No | "What categories or tags would be appropriate for this email?" |

Clicking a chip appends the prompt as a user message and triggers the agent loop immediately.

---

## Mailbox Adapter Layer

### `mailbox-adapter.ts`

```typescript
export interface EmailSummary {
  id: string;
  subject: string;
  from: string;
  receivedAt: string;   // ISO 8601
  isRead: boolean;
  hasReply: boolean;
  preview: string;      // first ~200 chars of body
}

export interface SearchOptions {
  query?: string;
  dateFrom?: string;    // ISO 8601
  dateTo?: string;
  from?: string;
}

export type ListFilter = 'today' | 'unread' | 'needs_reply';

export interface MailboxAdapter {
  readonly type: 'graph' | 'officejs';
  listEmails(filter: ListFilter, folder?: string): Promise<EmailSummary[]>;
  searchEmails(options: SearchOptions): Promise<EmailSummary[]>;
  getEmailBody(itemId: string): Promise<string>;
  draftNewEmail(to: string, subject: string, body: string): Promise<void>;
  replyToEmail(itemId: string, body: string): Promise<void>;
}
```

### `OfficeJsAdapter`

- `listEmails` — uses `Office.context.mailbox.getMessages()` or equivalent; active folder only, max 100 items
- `searchEmails` — filters already-loaded items client-side; no cross-folder search; subject + preview only
- `getEmailBody` — `item.body.getAsync(Office.CoercionType.Text)`; item must be in current folder
- `draftNewEmail` — `Office.context.mailbox.displayNewMessageForm()`
- `replyToEmail` — `Office.context.mailbox.displayReplyForm()`

### `GraphAdapter`

- `listEmails` — `GET /me/messages` with `$filter` for date/read; `$orderby=receivedDateTime desc`; `$top=50`
- `searchEmails` — `GET /me/messages?$search="query"` + optional `$filter` for date/sender; cross-folder
- `getEmailBody` — `GET /me/messages/{id}?$select=body`
- `draftNewEmail` — `POST /me/messages` (draft) then `Office.context.mailbox.displayMessageForm(draftId)`
- `replyToEmail` — `POST /me/messages/{id}/createReply` then display

### Capability detection

```typescript
export async function detectAdapter(): Promise<MailboxAdapter>
```

1. Call `Office.context.mailbox.getCallbackTokenAsync({ isRest: true })`
2. If token received → probe with a lightweight Graph call (`GET /me/mailboxSettings`)
3. Success → return `GraphAdapter(token)`
4. Any failure → return `OfficeJsAdapter()`

Detection runs once on `ChatPanel` mount. Result stored in component state and passed to `agent-loop.ts`.

---

## Agent Loop

### `agent-loop.ts`

```typescript
export async function runAgentLoop(
  messages: Message[],
  adapter: MailboxAdapter,
  settings: AddinSettings,
  onToolStatus: (label: string) => void
): Promise<string>
```

**Loop:**
1. Call `ai-client.sendChat(messages, tools, settings)` — passes tool definitions
2. If response is plain text → return it
3. If response contains tool calls:
   a. Append assistant message (with tool calls) to `messages`
   b. For each tool call: emit `onToolStatus(label)`, execute via `adapter`, append `tool` role result
   c. If iteration count ≥ 6 → break, return "I wasn't able to complete that in time. Please try a more specific request."
   d. Loop back to step 1
4. Return final plain text reply

### Tool definitions passed to the LLM

```typescript
const EMAIL_TOOLS = [
  {
    name: 'list_emails',
    description: 'List emails by filter. Use "today" for today\'s emails, "unread" for unread emails, "needs_reply" for emails awaiting a reply from the user.',
    parameters: {
      filter: { type: 'string', enum: ['today', 'unread', 'needs_reply'] },
      folder: { type: 'string', description: 'Optional folder name. Defaults to Inbox.' }
    }
  },
  {
    name: 'search_emails',
    description: 'Search emails by keyword, date range, or sender.',
    parameters: {
      query: { type: 'string' },
      date_from: { type: 'string', description: 'ISO 8601 date' },
      date_to:   { type: 'string', description: 'ISO 8601 date' },
      from:      { type: 'string', description: 'Sender email or name' }
    }
  },
  {
    name: 'get_email_body',
    description: 'Fetch the full body of a specific email by ID. Use after list_emails or search_emails to read content.',
    parameters: {
      item_id: { type: 'string' }
    }
  },
  {
    name: 'draft_new_email',
    description: 'Open a compose window pre-filled with recipient, subject, and body.',
    parameters: {
      to:      { type: 'string' },
      subject: { type: 'string' },
      body:    { type: 'string' }
    }
  },
  {
    name: 'reply_to_email',
    description: 'Open a compose window as a reply to a specific email.',
    parameters: {
      item_id: { type: 'string' },
      body:    { type: 'string' }
    }
  }
]
```

### System prompt structure

```
You are an AI email assistant running inside Microsoft Outlook.
You have access to the user's mailbox via tools. Use tools to retrieve
information before answering — do not guess email content.

Mailbox access level: {Full (Graph API) | Limited (inbox only, max 100 items)}.
{If limited: Inform the user when a request exceeds your access scope.}

Today's date: {ISO date}.

[CURRENT EMAIL — if active]
Subject: {subject}
From: {sender}
---
{body}
[/CURRENT EMAIL]
```

---

## `ai-client.ts` — Extended API

```typescript
export interface Message {
  role: 'system' | 'user' | 'assistant' | 'tool';
  content: string;
  tool_calls?: ToolCall[];       // assistant turn with tool invocations
  tool_call_id?: string;         // tool result turn
  name?: string;                 // tool name for tool result turns
}

export interface ToolCall {
  id: string;
  type: 'function';
  function: { name: string; arguments: string };
}

export async function sendChat(
  messages: Message[],
  tools: ToolDefinition[],
  settings: AddinSettings
): Promise<{ content: string | null; tool_calls: ToolCall[] | null }>
```

Sends `messages` + `tools` to `/chat/completions`. Returns either `content` (plain reply) or `tool_calls` (agent step). The LLM must be tool-calling capable (GPT-4o, Claude 3.5+, etc.).

---

## Context Injection

`office-mail.ts` — new function:

```typescript
export interface EmailContext {
  subject: string;
  sender: string;
  body: string;
}

export async function getEmailContext(): Promise<EmailContext | null>
```

Returns `null` when no item is active (app bar, or compose without a referenced message). Called once on mount; result stored in `ChatPanel` state and injected into the system prompt on every agent call.

---

## Manifest Changes

### App bar (personal tab)

Add to manifest root or `extensions[0]` (exact placement to be confirmed against v1.17 schema during implementation):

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

### Mail read context

```json
"contexts": ["mailCompose", "mailRead"]
```

---

## Error Handling

| Scenario | Behaviour |
|----------|-----------|
| AI call fails | Append assistant error message; log detail; allow retry |
| Tool execution fails | Append `tool` result with error description; LLM decides how to proceed |
| Agent loop hits max iterations | Return friendly message explaining the limit |
| No API key configured | Open `SettingsPanel` automatically on mount |
| Graph token unavailable | Fall back to `OfficeJsAdapter`; show "Limited access" badge |
| `getEmailContext` fails | Treat as `null`; do not block chat |

---

## Testing

- `ChatPanel` — mock `getEmailContext`, mock `runAgentLoop`; assert messages render, chips inject prompts, clear resets state, access badge reflects adapter type
- `agent-loop.ts` — mock `sendChat`; assert tool calls are executed, results fed back, max-iteration guard triggers
- `mailbox-adapter.ts` — mock Office.js globals and `fetch`; test both adapters independently; test `detectAdapter` fallback path
- `ai-client.ts` — mock `fetch`; assert tool_calls response is returned unparsed; assert message array passed correctly
- `office-mail.ts` — test `getEmailContext` with mock Office item

---

## Phase 2 — Calendar (spec only, not implemented)

Additional tools added to `EMAIL_TOOLS` when calendar scope is available:

| Tool | Graph only? | Description |
|------|------------|-------------|
| `get_calendar_events` | No (Office.js has calendar API) | List events in a date range |
| `find_meeting_slots` | Yes | Given attendees + duration, return free/busy slots |
| `create_meeting` | No | Create a calendar event with attendees |

When a user in limited-access mode requests calendar operations requiring Graph, the agent responds explaining the access requirement.

---

## Out of Scope (v1)

- Chat history persistence across sessions
- Streaming / token-by-token response rendering
- File attachments in chat
- Batch operations on multiple selected emails
- Calendar integration (Phase 2)
