# Design — Live email context on `ItemChanged`

**Date**: 2026-07-02
**Status**: approved (design)

## Problem

`ChatPanel` fetches the current mail only once, on mount
(`useEffect(..., [])`). Since the panel became pinnable and can open without a
selected message, switching mail (selection or opening) doesn't refresh
`emailContext`: it stays stale, or `null` if the panel was opened without a
selection. Result: the LLM doesn't receive the `[CURRENT EMAIL]` block for the
mail actually displayed.

The infrastructure already exists: `EmailContext` (`office-mail.ts`), the
`[CURRENT EMAIL]` block in `buildSystemPrompt` (`agent-loop.ts`), and the
context pill (`ChatPanel.tsx`). All that's missing is subscribing to Outlook's
`ItemChanged` event.

## Decision

**Live** update: subscribe to `Office.EventType.ItemChanged`. As soon as
the user selects or opens another mail, the context and the pill update
automatically, without reloading the panel.

## Architecture

Layer separation is preserved: all Office.js calls stay in
`office-mail.ts`, no component imports Office directly.

### `office-mail.ts` — Office.js boundary

Two new exported functions:

- `addItemChangedHandler(handler: () => void): void`
  → `Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, handler)`
- `removeItemChangedHandler(handler: () => void): void`
  → `Office.context.mailbox.removeHandlerAsync(Office.EventType.ItemChanged, { handler })`

The handler passed by the component receives no Office argument: it simply
calls `getEmailContext()` again.

### `ChatPanel.tsx`

In the mount `useEffect`, after the initial context load: register a handler
that re-runs `getEmailContext()` then `setEmailContext(ctx)`. Cleanup via
`removeItemChangedHandler` on unmount.

The context pill (already wired to `emailContext`) and the system prompt
(built on every send via `buildSystemPrompt`) then always reflect the
current mail.

## Flow

1. The user selects / opens a mail.
2. Outlook emits `ItemChanged`.
3. The handler calls `getEmailContext()`.
4. `setEmailContext(ctx)` updates the state.
5. Pill refreshed; the next message includes an up-to-date `[CURRENT EMAIL]`
   block.

Without a selection, `getEmailContext()` returns `null`: pill hidden, no
email block injected.

## Error handling

`getEmailContext()` already swallows its errors and returns `null`. Behavior
unchanged: an unreadable mail simply hides the context, without crashing.

## Tests

- `tests/vitest.setup.ts`: add `addHandlerAsync` / `removeHandlerAsync` to
  the `mailbox` mock, and `EventType: { ItemChanged: 'olkItemSelectedChanged' }`.
- `tests/office-mail.test.ts`: `addItemChangedHandler` /
  `removeItemChangedHandler` call the Office API with
  `Office.EventType.ItemChanged`.
- `tests/components/ChatPanel.test.tsx`:
  `ChatPanel_WhenItemChanges_RefreshesContextPill` — mount, capture the
  registered handler, change the value returned by `getEmailContext`, invoke
  the handler, verify the new pill appears.

## Out of scope (YAGNI)

- Enriching `EmailContext` (recipients, date, attachments).
- Context in compose mode.

The current fields are kept: subject, sender, body.
