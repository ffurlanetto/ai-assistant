# Live Email Context Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Refresh the LLM's email context live when the user selects or opens another mail, via the Outlook `ItemChanged` event.

**Architecture:** Two boundary functions in `office-mail.ts` wrap `addHandlerAsync` / `removeHandlerAsync` for `Office.EventType.ItemChanged`. `ChatPanel` registers a handler on mount that calls `getEmailContext()` again and updates the `emailContext` state; cleanup on unmount. The context pill and `buildSystemPrompt` (already wired to `emailContext`) then always reflect the current mail.

**Tech Stack:** TypeScript · React 18 · Office.js (Outlook) · Vitest + React Testing Library.

## Global Constraints

- No Office.js calls outside `office-mail.ts` (boundary) — components never import Office directly.
- Office.js mocked at the module level in tests; no real Office runtime in CI.
- Minimum Outlook requirement set 1.5.
- Test naming: `[Subject]_[Scenario]_[ExpectedResult]`.
- `npm run test`, `npm run lint`, `npx tsc --noEmit` green before every commit.
- Never log sensitive data (email content, PII).

## Files touched

- `src/taskpane/office-mail.ts` — add `addItemChangedHandler` / `removeItemChangedHandler`.
- `src/taskpane/components/ChatPanel.tsx` — subscribe/unsubscribe in the mount `useEffect`.
- `tests/vitest.setup.ts` — mock `addHandlerAsync` / `removeHandlerAsync` + `EventType`.
- `tests/office-mail.test.ts` — tests for the two new boundary functions.
- `tests/components/ChatPanel.test.tsx` — test that the pill refreshes on `ItemChanged`.

---

### Task 1: `ItemChanged` boundary functions in `office-mail.ts`

**Files:**
- Modify: `src/taskpane/office-mail.ts`
- Modify: `tests/vitest.setup.ts`
- Test: `tests/office-mail.test.ts`

**Interfaces:**
- Consumes: `Office.context.mailbox.addHandlerAsync`, `removeHandlerAsync`, `Office.EventType.ItemChanged` (Office.js).
- Produces:
  - `addItemChangedHandler(handler: () => void): void`
  - `removeItemChangedHandler(): void`

  Note: `Office.context.mailbox.removeHandlerAsync` (Mailbox surface) doesn't
  support filtering by handler — it removes all handlers for the event. So we don't
  pass a handler, and `removeItemChangedHandler` takes no argument.

- [ ] **Step 1: Extend the Office mock (setup) to support handlers**

In `tests/vitest.setup.ts`, add the functions under `mailbox` and expose `EventType`.

Add the `EventType` key to the `Office` object (next to `HostType`):

```typescript
  EventType: { ItemChanged: 'olkItemSelectedChanged' },
```

And in `context.mailbox`, next to `item`, add:

```typescript
      addHandlerAsync: vi.fn(),
      removeHandlerAsync: vi.fn(),
```

- [ ] **Step 2: Write the failing tests**

Create/complete `tests/office-mail.test.ts` with:

```typescript
import { describe, it, expect, vi, beforeEach } from 'vitest';
import { addItemChangedHandler, removeItemChangedHandler } from '../src/taskpane/office-mail';

describe('office-mail ItemChanged handlers', () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it('addItemChangedHandler_WhenCalled_RegistersItemChangedHandler', () => {
    const handler = vi.fn();
    addItemChangedHandler(handler);

    const addMock = vi.mocked(Office.context.mailbox.addHandlerAsync);
    expect(addMock).toHaveBeenCalledTimes(1);
    expect(addMock.mock.calls[0][0]).toBe(Office.EventType.ItemChanged);
    expect(addMock.mock.calls[0][1]).toBe(handler);
  });

  it('removeItemChangedHandler_WhenCalled_UnregistersItemChangedHandler', () => {
    removeItemChangedHandler();

    const removeMock = vi.mocked(Office.context.mailbox.removeHandlerAsync);
    expect(removeMock).toHaveBeenCalledTimes(1);
    expect(removeMock.mock.calls[0][0]).toBe(Office.EventType.ItemChanged);
    expect(removeMock.mock.calls[0]).toHaveLength(1);
  });
});
```

- [ ] **Step 3: Run the tests, verify failure**

Run: `npm run test -- tests/office-mail.test.ts`
Expected: FAIL — `addItemChangedHandler is not a function` (export missing).

- [ ] **Step 4: Implement the boundary functions**

Add at the end of `src/taskpane/office-mail.ts`:

```typescript
/** Register a handler fired when the selected/opened mail item changes. */
export function addItemChangedHandler(handler: () => void): void {
  Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, handler);
}

/**
 * Remove all ItemChanged handlers. The Mailbox API does not support removing a
 * single handler; since the add-in registers only one, this is equivalent.
 */
export function removeItemChangedHandler(): void {
  Office.context.mailbox.removeHandlerAsync(Office.EventType.ItemChanged);
}
```

- [ ] **Step 5: Run the tests, verify success**

Run: `npm run test -- tests/office-mail.test.ts`
Expected: PASS (2 tests).

- [ ] **Step 6: Type check + lint**

Run: `npx tsc --noEmit && npm run lint`
Expected: zero errors, zero warnings.

- [ ] **Step 7: Commit**

```bash
git add src/taskpane/office-mail.ts tests/office-mail.test.ts tests/vitest.setup.ts
git commit -m "feat: add ItemChanged handler boundary functions in office-mail

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

### Task 2: Live subscription in `ChatPanel`

**Files:**
- Modify: `src/taskpane/components/ChatPanel.tsx:36-41`
- Test: `tests/components/ChatPanel.test.tsx`

**Interfaces:**
- Consumes: `addItemChangedHandler(handler: () => void): void`, `removeItemChangedHandler(): void` (Task 1), `getEmailContext(): Promise<EmailContext | null>` (existing).
- Produces: (no new public API — internal component behavior.)

- [ ] **Step 1: Extend the office-mail module mock in the test**

In `tests/components/ChatPanel.test.tsx`, replace the `vi.mock` for `office-mail` (lines 7-9) with a version that also exposes the handlers and captures the registered handler:

```typescript
vi.mock('../../src/taskpane/office-mail', () => ({
  getEmailContext: vi.fn().mockResolvedValue(null),
  addItemChangedHandler: vi.fn(),
  removeItemChangedHandler: vi.fn(),
}));
```

And complete the import (line 29):

```typescript
import {
  getEmailContext,
  addItemChangedHandler,
  removeItemChangedHandler,
} from '../../src/taskpane/office-mail';
```

- [ ] **Step 2: Write the failing test**

Add inside `describe('ChatPanel', ...)`:

```typescript
  it('ChatPanel_WhenItemChanges_RefreshesContextPill', async () => {
    vi.mocked(getEmailContext).mockResolvedValue({
      subject: 'First subject',
      from: 'a@corp.com',
      body: 'First body.',
    });

    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => expect(screen.queryByText(/First subject/)).not.toBeNull());

    // A handler must have been registered on mount.
    expect(addItemChangedHandler).toHaveBeenCalledTimes(1);
    const registeredHandler = vi.mocked(addItemChangedHandler).mock.calls[0][0];

    // Simulate the user selecting a different email.
    vi.mocked(getEmailContext).mockResolvedValue({
      subject: 'Second subject',
      from: 'b@corp.com',
      body: 'Second body.',
    });
    registeredHandler();

    await waitFor(() => expect(screen.queryByText(/Second subject/)).not.toBeNull());
    expect(screen.queryByText(/First subject/)).toBeNull();
  });
```

Also add `addItemChangedHandler`, `removeItemChangedHandler` to the resets if needed; `vi.clearAllMocks()` (line 41) already covers them.

- [ ] **Step 3: Run the test, verify failure**

Run: `npm run test -- tests/components/ChatPanel.test.tsx -t RefreshesContextPill`
Expected: FAIL — `addItemChangedHandler` never called (0 times) because the component doesn't subscribe yet.

- [ ] **Step 4: Implement the subscription in the component**

In `src/taskpane/components/ChatPanel.tsx`, add the imports from `office-mail` (line 6):

```typescript
import { getEmailContext, addItemChangedHandler, removeItemChangedHandler } from "../office-mail";
```

Replace the mount `useEffect` (lines 36-41) with:

```typescript
  useEffect(() => {
    void Promise.all([detectAdapter(loadSettings()), getEmailContext()]).then(([det, ctx]) => {
      setAdapter(det);
      setEmailContext(ctx);
    });

    const refreshContext = () => {
      void getEmailContext().then(ctx => setEmailContext(ctx));
    };
    addItemChangedHandler(refreshContext);
    return () => removeItemChangedHandler();
  }, []);
```

- [ ] **Step 5: Run the targeted test, verify success**

Run: `npm run test -- tests/components/ChatPanel.test.tsx -t RefreshesContextPill`
Expected: PASS.

- [ ] **Step 6: Full suite + type check + lint**

Run: `npm run test && npx tsc --noEmit && npm run lint`
Expected: all tests green, zero type errors, zero lint warnings.

- [ ] **Step 7: Commit**

```bash
git add src/taskpane/components/ChatPanel.tsx tests/components/ChatPanel.test.tsx
git commit -m "feat: refresh email context live on ItemChanged in ChatPanel

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

## Self-Review

**Spec coverage:**
- Boundary functions `add/removeItemChangedHandler` → Task 1. ✓
- Subscribe/unsubscribe in `ChatPanel` → Task 2. ✓
- Mock `addHandlerAsync`/`removeHandlerAsync` + `EventType` → Task 1 Step 1. ✓
- office-mail tests → Task 1; pill-on-ItemChanged test → Task 2. ✓
- Null flow (no selection): covered by `getEmailContext`'s existing behavior of returning `null`; no new code required. ✓
- Out of scope (EmailContext enrichment, compose mode): not planned. ✓

**Placeholder scan:** no TBD/TODO; all step code is complete.

**Type consistency:** `addItemChangedHandler(handler: () => void)` / `removeItemChangedHandler(handler: () => void)` identical between Task 1 (production) and Task 2 (consumption) and the tests.
