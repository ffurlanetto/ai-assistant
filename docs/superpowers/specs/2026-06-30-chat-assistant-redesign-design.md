# Design: Chat-first AI Assistant with App Bar Presence

**Date:** 2026-06-30
**Status:** Approved

---

## Overview

Redesign the Outlook add-in from a tab-based action panel into a persistent, context-aware AI chat assistant — modelled on Microsoft Copilot. The add-in gains an app bar icon (visible at all times in Outlook's left navigation rail) and replaces the 4 tab components with a single conversational chat interface augmented by quick action chips.

---

## Goals

- Surface the add-in as a first-class app in Outlook's left navigation (app bar icon via `staticTabs`)
- Replace tab-based UX with a chat-first LLM interface
- Retain the 4 core capabilities (summarize, draft, sort, categorize) as quick action chips that inject pre-written prompts
- Support both independent use (no email selected) and contextual use (email active — context injected automatically)

---

## Architecture

### Three layers of change

**1. Manifest (`manifest.json`)**
- Add `staticTabs` entry pointing to `taskpane.html` — makes the add-in appear in Outlook's left app bar
- Add `mailRead` to ribbon `contexts` (currently only `mailCompose`) — ribbon button appears when reading emails too
- Rename ribbon button label from "Show Task Pane" to "Open AI Assistant"

**2. UI (React components)**

Files deleted:
- `src/taskpane/components/TabBar.tsx`
- `src/taskpane/components/SummarizeTab.tsx`
- `src/taskpane/components/DraftTab.tsx`
- `src/taskpane/components/SortTab.tsx`
- `src/taskpane/components/CategoriesTab.tsx`

Files added:
- `src/taskpane/components/ChatPanel.tsx` — main chat container (context pill + message list + input area)
- `src/taskpane/components/ChatMessage.tsx` — single message bubble (user / assistant / typing indicator)
- `src/taskpane/components/QuickActions.tsx` — row of 4 chip buttons above the input

Files modified:
- `src/taskpane/App.tsx` — simplified to render `<ChatPanel>` + settings toggle; no tab state
- `src/taskpane/office-mail.ts` — add `getEmailContext(): Promise<EmailContext | null>`
- `src/taskpane/ai-client.ts` — extend to accept message history array (multi-turn)

**3. AI client**
- `ai-client.ts` currently makes single-turn calls; extend to accept `Message[]` and send full history to `/chat/completions`
- System prompt is dynamic: generic assistant baseline + email content block when context is available

---

## Component Design

### `ChatPanel`

Three vertically stacked areas:

```
┌─────────────────────────────────┐
│ AI Assistant          ⚙  🗑     │  ← header: title + settings gear + clear chat
├─────────────────────────────────┤
│ 📧 Re: Q3 Budget Review         │  ← context pill (hidden when no email)
├─────────────────────────────────┤
│                                 │
│   [Assistant bubble]            │  ← scrollable message list
│              [User bubble]      │
│   [Assistant bubble]            │
│   [···]                         │  ← typing indicator
│                                 │
├─────────────────────────────────┤
│ Summarize  Draft  Folder  Tags  │  ← quick action chips
│ ┌───────────────────────┐ [→]  │  ← text input + send
│ └───────────────────────┘      │
└─────────────────────────────────┘
```

- Context pill: shown when `EmailContext` is non-null; displays email subject; informational only
- Message list: flex column, scrollable, auto-scrolls to bottom on new message
- Typing indicator: animated three-dot component shown while `isLoading === true`
- Quick action chips: disabled with tooltip "Open an email first" when no email context
- Input: multiline-capable text field; Enter sends (Shift+Enter newline); disabled while loading
- Clear chat: resets `messages` state to `[]`, preserves email context

### `ChatMessage`

Props: `role: 'user' | 'assistant'`, `content: string`, `isTyping?: boolean`

- User: right-aligned, brand accent background
- Assistant: left-aligned, neutral subtle background
- Typing: left-aligned, shows animated dots instead of content
- Content rendered as plain text (no HTML injection); newlines preserved via CSS `white-space: pre-wrap`

### `QuickActions`

Four chips, each with a label and a pre-written prompt:

| Chip | Injected prompt |
|------|----------------|
| Summarize | "Please summarize the current email in concise bullet points." |
| Draft Reply | "Please draft a professional reply to this email." |
| Suggest Folder | "Based on this email, which folder should it be filed in and why?" |
| Suggest Tags | "What categories or tags would be appropriate for this email?" |

Clicking a chip appends the prompt as a user message and immediately triggers the AI call — no extra confirmation step.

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

- Returns `null` when no item is selected (app bar opened independently, or compose window without a referenced message)
- Returns subject, sender display name, and plain-text body when an email item is active
- Called once on `ChatPanel` mount; result stored in component state
- Injected into AI system prompt as a fenced block:

```
You are an AI email assistant for Microsoft Outlook.

[CURRENT EMAIL]
Subject: {subject}
From: {sender}
---
{body}
[/CURRENT EMAIL]
```

When context is null, the system prompt omits the email block and the add-in works as a general assistant.

---

## Multi-turn AI Client

`ai-client.ts` — extended signature:

```typescript
export interface Message {
  role: 'system' | 'user' | 'assistant';
  content: string;
}

export async function sendChat(messages: Message[], settings: AddinSettings): Promise<string>
```

- Sends full `messages` array to `/chat/completions`
- `ChatPanel` prepends the system message (with or without email context) before calling
- History accumulated in `useState<Message[]>` — session-scoped, no persistence
- On clear chat: history reset to `[]`; system message reconstructed fresh on next send

---

## Manifest Changes

Add to `extensions[0]`:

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

Add `mailRead` to ribbon contexts:

```json
"contexts": ["mailCompose", "mailRead"]
```

---

## Error Handling

- AI call fails: append an assistant message with a user-friendly error ("Something went wrong — please try again."); log detail to console
- No API key configured: `ChatPanel` detects missing settings on mount and opens `SettingsPanel` automatically (same behaviour as current tabs)
- Email context fetch fails: treat as `null` (no context); do not block the chat

---

## Testing

- `ChatPanel` unit tests: mock `getEmailContext` (returns context or null), mock `sendChat`; assert messages render, chips inject correct prompts, clear resets state
- `office-mail.ts` — new `getEmailContext` tested with mock Office context (existing mock setup in `vitest.setup.ts`)
- `ai-client.ts` — new multi-turn `sendChat` tested with mock `fetch`; assert message array is passed correctly
- Deleted tab components: remove their test files

---

## Out of Scope (v1)

- Chat history persistence across sessions
- Streaming / token-by-token response rendering
- File attachments or inline images in chat
- Multi-email context (batch operations)
