# Graph/NAA Auth Flow Rework Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Fix the Graph/NAA auth flow — never a popup on mount, EWS reachable on-premises, and a "Connect account" action from a user gesture.

**Architecture:** `office-auth.ts` splits token acquisition into silent vs. interactive and exposes `isNaaSupported()`. `detectAdapter` (on mount) is gated on NAA support and only uses the silent path; `connectGraphAdapter` does the interactive acquisition from a click. `ChatPanel` shows a "Connect account" MessageBar when the adapter is `unavailable`.

**Tech Stack:** TypeScript · React 18 · Fluent UI v9 (`@fluentui/react-components`) · `@azure/msal-browser` (NAA) · Office.js · Vitest + React Testing Library.

## Global Constraints

- All Office.js / MSAL calls stay in `office-auth.ts` / `mailbox-adapter.ts` (boundary); no component imports Office or MSAL directly.
- Never an interactive popup outside a user gesture.
- Never log tokens or PII; auth errors logged via `debugLog` with the error **name** only, never the message.
- Fluent UI v9 only.
- `clientId` resolved everywhere via `settings.graphClientId || GRAPH_CLIENT_ID`.
- NAA requirement set checked via `Office.context.requirements.isSetSupported("NestedAppAuth", "1.1")`.
- Test naming: `[Subject]_[Scenario]_[ExpectedResult]`.
- `npm run test`, `npx tsc --noEmit`, `npm run lint` green before every commit.

## Files touched

- `src/taskpane/office-auth.ts` — replaces `getGraphToken` with `getGraphTokenSilent` + `getGraphTokenInteractive`; adds `isNaaSupported`.
- `src/taskpane/mailbox-adapter.ts` — `detectAdapter` gated on NAA; adds `connectGraphAdapter`; rewords `CONNECT_ACCOUNT_MESSAGE`; updates the import.
- `src/taskpane/components/ChatPanel.tsx` — inline "Connect account" button.
- `tests/vitest.setup.ts` — mock `Office.context.requirements.isSetSupported`.
- `tests/office-auth.test.ts` — rewritten for the new API.
- `tests/mailbox-adapter.test.ts` — updates the `detectAdapter` tests + adds `connectGraphAdapter`.
- `tests/mailbox-adapter.real-config.test.ts` — **new**, guard test #8 with real config.
- `tests/components/ChatPanel.test.tsx` — Connect button tests.

---

### Task 1: Core of the auth flow (office-auth + detectAdapter)

**Files:**
- Modify: `src/taskpane/office-auth.ts`
- Modify: `src/taskpane/mailbox-adapter.ts:2` (import) and the `detectAdapter` block
- Modify: `tests/vitest.setup.ts`
- Modify: `tests/office-auth.test.ts`
- Modify: `tests/mailbox-adapter.test.ts`
- Create: `tests/mailbox-adapter.real-config.test.ts`

**Interfaces:**
- Consumes: `createNestablePublicClientApplication` (`@azure/msal-browser`), `Office.context.requirements.isSetSupported`, `GRAPH_CLIENT_ID` (`./config`), `AddinSettings` (`./settings`).
- Produces:
  - `getGraphTokenSilent(clientId: string): Promise<string | null>`
  - `getGraphTokenInteractive(clientId: string): Promise<string | null>`
  - `isNaaSupported(): boolean`
  - `detectAdapter(settings: AddinSettings): Promise<MailboxAdapter>` (revised behavior)
  - `connectGraphAdapter(settings: AddinSettings): Promise<MailboxAdapter>`

- [ ] **Step 1: Add the `requirements` mock to the Office setup**

In `tests/vitest.setup.ts`, add inside the `context` object (at the same level as `mailbox` and `roamingSettings`):

```typescript
    requirements: {
      isSetSupported: vi.fn(() => true),
    },
```

- [ ] **Step 2: Rewrite `tests/office-auth.test.ts` (failing tests)**

Replace **all** of `tests/office-auth.test.ts`'s content with:

```typescript
import { describe, it, expect, vi, beforeEach } from 'vitest';
import { createNestablePublicClientApplication } from '@azure/msal-browser';
import {
  getGraphTokenSilent,
  getGraphTokenInteractive,
  isNaaSupported,
  __resetMsalForTests,
} from '../src/taskpane/office-auth';

vi.mock('@azure/msal-browser', () => ({
  createNestablePublicClientApplication: vi.fn(),
}));

function mockPca(overrides: Partial<{ silent: unknown; popup: unknown }>) {
  const acquireTokenSilent = vi.fn();
  const acquireTokenPopup = vi.fn();
  if (overrides.silent instanceof Error) acquireTokenSilent.mockRejectedValue(overrides.silent);
  else acquireTokenSilent.mockResolvedValue(overrides.silent);
  if (overrides.popup instanceof Error) acquireTokenPopup.mockRejectedValue(overrides.popup);
  else acquireTokenPopup.mockResolvedValue(overrides.popup);
  vi.mocked(createNestablePublicClientApplication).mockResolvedValue({
    acquireTokenSilent,
    acquireTokenPopup,
  } as never);
  return { acquireTokenSilent, acquireTokenPopup };
}

describe('office-auth token acquisition', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    __resetMsalForTests();
  });

  it('GetGraphTokenSilent_WhenAcquireSucceeds_ReturnsToken', async () => {
    const { acquireTokenPopup } = mockPca({ silent: { accessToken: 'silent-token' } });
    const token = await getGraphTokenSilent('client-123');
    expect(token).toBe('silent-token');
    expect(acquireTokenPopup).not.toHaveBeenCalled();
  });

  it('GetGraphTokenSilent_WhenAcquireFails_ReturnsNullWithoutPopup', async () => {
    const { acquireTokenPopup } = mockPca({ silent: new Error('no_account_error') });
    const token = await getGraphTokenSilent('client-123');
    expect(token).toBeNull();
    expect(acquireTokenPopup).not.toHaveBeenCalled();
  });

  it('GetGraphTokenSilent_WhenNoClientId_ReturnsNull', async () => {
    const token = await getGraphTokenSilent('');
    expect(token).toBeNull();
    expect(createNestablePublicClientApplication).not.toHaveBeenCalled();
  });

  it('GetGraphTokenInteractive_WhenPopupSucceeds_ReturnsToken', async () => {
    mockPca({ popup: { accessToken: 'popup-token' } });
    const token = await getGraphTokenInteractive('client-123');
    expect(token).toBe('popup-token');
  });

  it('GetGraphTokenInteractive_WhenPopupFails_ReturnsNull', async () => {
    mockPca({ popup: new Error('user cancelled') });
    const token = await getGraphTokenInteractive('client-123');
    expect(token).toBeNull();
  });

  it('IsNaaSupported_DelegatesToIsSetSupported', () => {
    vi.mocked(Office.context.requirements.isSetSupported).mockReturnValue(true);
    expect(isNaaSupported()).toBe(true);
    expect(Office.context.requirements.isSetSupported).toHaveBeenCalledWith('NestedAppAuth', '1.1');
  });
});
```

- [ ] **Step 3: Run, verify failure**

Run: `npm run test -- tests/office-auth.test.ts`
Expected: FAIL — `getGraphTokenSilent is not a function` (exports missing).

- [ ] **Step 4: Implement the new API in `office-auth.ts`**

In `src/taskpane/office-auth.ts`, replace **the whole** `getGraphToken` function (the `export async function getGraphToken(...) { ... }` block) with the following three exports; leave `GRAPH_SCOPES`, `AUTHORITY`, `getMsalInstance`, `__resetMsalForTests` unchanged:

```typescript
/**
 * Acquires a Graph token silently (no UI). Returns null on any failure — the
 * caller degrades gracefully; interactive sign-in happens only from a user
 * gesture via {@link getGraphTokenInteractive}.
 */
export async function getGraphTokenSilent(clientId: string): Promise<string | null> {
  if (!clientId) {
    return null;
  }
  try {
    const pca = await getMsalInstance(clientId);
    const result = await pca.acquireTokenSilent({ scopes: GRAPH_SCOPES });
    debugLog("auth:silent", "token acquired");
    return result.accessToken;
  } catch (error) {
    debugLog("auth:silent-failed", error instanceof Error ? error.name : "unknown");
    return null;
  }
}

/**
 * Acquires a Graph token via an interactive popup. MUST be called from a
 * synchronous user-gesture handler (e.g. a button click) or the browser blocks
 * the popup. Returns null on blocked/cancelled/declined.
 */
export async function getGraphTokenInteractive(clientId: string): Promise<string | null> {
  if (!clientId) {
    return null;
  }
  try {
    const pca = await getMsalInstance(clientId);
    const result = await pca.acquireTokenPopup({ scopes: GRAPH_SCOPES });
    debugLog("auth:popup", "token acquired");
    return result.accessToken;
  } catch (error) {
    debugLog("auth:popup-failed", error instanceof Error ? error.name : "unknown");
    return null;
  }
}

/** True when the host supports Nested App Authentication (Exchange Online). */
export function isNaaSupported(): boolean {
  return Office.context.requirements.isSetSupported("NestedAppAuth", "1.1");
}
```

Update the file-header doc-comment if needed (it must no longer mention `getGraphToken`).

- [ ] **Step 5: Run the office-auth tests, verify success**

Run: `npm run test -- tests/office-auth.test.ts`
Expected: PASS (6 tests).

- [ ] **Step 6: Update `tests/mailbox-adapter.test.ts` (expected compile-break)**

In `tests/mailbox-adapter.test.ts`:

6a. Replace the office-auth mock (lines ~6-8) and the import (line ~3):

```typescript
import { getGraphTokenSilent, getGraphTokenInteractive, isNaaSupported } from '../src/taskpane/office-auth';
```

```typescript
vi.mock('../src/taskpane/office-auth', () => ({
  getGraphTokenSilent: vi.fn(),
  getGraphTokenInteractive: vi.fn(),
  isNaaSupported: vi.fn(() => true),
}));
```

6b. Replace **the whole** `describe('detectAdapter', () => { ... })` block with:

```typescript
describe('detectAdapter', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    configMock.GRAPH_CLIENT_ID = '';
    vi.mocked(isNaaSupported).mockReturnValue(true);
  });

  it('DetectAdapter_WhenNoClientId_ReturnsOfficeJsAdapter', async () => {
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: '' });
    expect(adapter.type).toBe('officejs');
    expect(getGraphTokenSilent).not.toHaveBeenCalled();
  });

  it('DetectAdapter_WhenNaaUnsupported_ReturnsOfficeJsAdapter', async () => {
    vi.mocked(isNaaSupported).mockReturnValue(false);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: 'client-123' });
    expect(adapter.type).toBe('officejs');
    expect(getGraphTokenSilent).not.toHaveBeenCalled();
  });

  it('DetectAdapter_WhenNaaSupportedAndSilentToken_ReturnsGraphAdapter', async () => {
    vi.mocked(getGraphTokenSilent).mockResolvedValue('graph-token-xyz');
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: 'client-123' });
    expect(adapter.type).toBe('graph');
    expect(getGraphTokenSilent).toHaveBeenCalledWith('client-123');
  });

  it('DetectAdapter_WhenNaaSupportedAndNoToken_ReturnsUnavailableAdapter', async () => {
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: 'client-123' });
    expect(adapter.type).toBe('unavailable');
  });

  it('DetectAdapter_WhenSettingsOverridePresent_TakesPrecedenceOverHardcoded', async () => {
    configMock.GRAPH_CLIENT_ID = 'hardcoded-app-id';
    vi.mocked(getGraphTokenSilent).mockResolvedValue('graph-token-xyz');
    await detectAdapter({ ...BASE_SETTINGS, graphClientId: 'override-id' });
    expect(getGraphTokenSilent).toHaveBeenCalledWith('override-id');
  });
});

describe('connectGraphAdapter', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    configMock.GRAPH_CLIENT_ID = '';
  });

  it('ConnectGraphAdapter_WhenInteractiveToken_ReturnsGraphAdapter', async () => {
    vi.mocked(getGraphTokenInteractive).mockResolvedValue('graph-token-xyz');
    const adapter = await connectGraphAdapter({ ...BASE_SETTINGS, graphClientId: 'client-123' });
    expect(adapter.type).toBe('graph');
    expect(getGraphTokenInteractive).toHaveBeenCalledWith('client-123');
  });

  it('ConnectGraphAdapter_WhenInteractiveFails_ReturnsUnavailableAdapter', async () => {
    vi.mocked(getGraphTokenInteractive).mockResolvedValue(null);
    const adapter = await connectGraphAdapter({ ...BASE_SETTINGS, graphClientId: 'client-123' });
    expect(adapter.type).toBe('unavailable');
  });
});
```

6c. Add `connectGraphAdapter` to the import from mailbox-adapter (line ~2):

```typescript
import { OfficeJsAdapter, GraphAdapter, detectAdapter, connectGraphAdapter } from '../src/taskpane/mailbox-adapter';
```

6d. In the `describe('UnavailableMailboxAdapter', ...)` block, replace both occurrences of:

```typescript
    vi.mocked(getGraphToken).mockResolvedValue(null);
```

with:

```typescript
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
```

- [ ] **Step 7: Create the real-config guard test `tests/mailbox-adapter.real-config.test.ts`**

This test does **not** call `vi.mock('../src/taskpane/config')`, so it exercises the real `GRAPH_CLIENT_ID`. Create the file:

```typescript
import { describe, it, expect, vi, beforeEach } from 'vitest';
import { detectAdapter } from '../src/taskpane/mailbox-adapter';
import { GRAPH_CLIENT_ID } from '../src/taskpane/config';
import type { AddinSettings } from '../src/taskpane/settings';

// office-auth is mocked; config is deliberately NOT mocked so the real shipped
// GRAPH_CLIENT_ID default is exercised (guards EWS reachability on-premises).
vi.mock('../src/taskpane/office-auth', () => ({
  getGraphTokenSilent: vi.fn().mockResolvedValue(null),
  getGraphTokenInteractive: vi.fn(),
  isNaaSupported: vi.fn(() => false),
}));

const BASE_SETTINGS: AddinSettings = {
  baseUrl: 'https://api.openai.com/v1',
  apiKey: 'sk-test',
  model: 'gpt-4o-mini',
  graphClientId: '',
};

describe('detectAdapter with real config', () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it('DetectAdapter_WithRealGraphClientIdAndNaaUnsupported_ReturnsOfficeJsAdapter', async () => {
    // The shipped default must be non-empty for this guard to be meaningful.
    expect(GRAPH_CLIENT_ID).not.toBe('');
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: '' });
    expect(adapter.type).toBe('officejs');
  });
});
```

- [ ] **Step 8: Run the mailbox-adapter tests, verify compile/execution failure**

Run: `npm run test -- tests/mailbox-adapter.test.ts tests/mailbox-adapter.real-config.test.ts`
Expected: FAIL — `connectGraphAdapter` doesn't exist yet; `detectAdapter` doesn't consult `isNaaSupported`.

- [ ] **Step 9: Implement `detectAdapter` + `connectGraphAdapter` + message in `mailbox-adapter.ts`**

9a. Replace the import (line 2):

```typescript
import { getGraphTokenSilent, getGraphTokenInteractive, isNaaSupported } from "./office-auth";
```

9b. Replace the `CONNECT_ACCOUNT_MESSAGE` constant (lines 7-10) with:

```typescript
const CONNECT_ACCOUNT_MESSAGE =
  "Connect your account to search your mailbox. " +
  "Summarizing, drafting, and replying to the currently open email still work.";
```

9c. Replace **the whole** `detectAdapter` function with:

```typescript
export async function detectAdapter(settings: AddinSettings): Promise<MailboxAdapter> {
  const clientId = settings.graphClientId || GRAPH_CLIENT_ID;
  // No Graph app configured, or the host has no NAA (on-premises Exchange):
  // use EWS via Office.js. Never trigger interactive auth here (page load).
  if (!clientId || !isNaaSupported()) {
    debugLog("adapter", "officejs (ews)");
    return new OfficeJsAdapter();
  }
  const token = await getGraphTokenSilent(clientId);
  if (token) {
    debugLog("adapter", "graph");
    return new GraphAdapter(`Bearer ${token}`);
  }
  debugLog("adapter", "unavailable (not signed in)");
  return new UnavailableMailboxAdapter();
}

/**
 * Interactive sign-in for Graph. Call ONLY from a user-gesture handler.
 * Returns a GraphAdapter on success, else UnavailableMailboxAdapter.
 */
export async function connectGraphAdapter(settings: AddinSettings): Promise<MailboxAdapter> {
  const clientId = settings.graphClientId || GRAPH_CLIENT_ID;
  const token = await getGraphTokenInteractive(clientId);
  if (token) {
    debugLog("adapter", "graph (connected)");
    return new GraphAdapter(`Bearer ${token}`);
  }
  debugLog("adapter", "unavailable (connect failed)");
  return new UnavailableMailboxAdapter();
}
```

- [ ] **Step 10: Full suite + tsc + lint**

Run: `npm run test && npx tsc --noEmit && npm run lint`
Expected: all tests green (office-auth 6, mailbox-adapter updated, real-config 1), zero type errors, zero lint warnings.

- [ ] **Step 11: Commit**

```bash
git add src/taskpane/office-auth.ts src/taskpane/mailbox-adapter.ts tests/office-auth.test.ts tests/mailbox-adapter.test.ts tests/mailbox-adapter.real-config.test.ts tests/vitest.setup.ts
git commit -m "feat: silent-only auth on load, NAA-gated adapter, interactive connect

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

### Task 2: "Connect account" button in ChatPanel

**Files:**
- Modify: `src/taskpane/components/ChatPanel.tsx`
- Test: `tests/components/ChatPanel.test.tsx`

**Interfaces:**
- Consumes: `connectGraphAdapter(settings: AddinSettings): Promise<MailboxAdapter>` (Task 1), `detectAdapter` (existing), `loadSettings()` (existing), `MailboxAdapter` with `type: "graph" | "officejs" | "unavailable"`.
- Produces: (internal component behavior — no public API.)

- [ ] **Step 1: Extend the mailbox-adapter mock in the test**

In `tests/components/ChatPanel.test.tsx`, replace the `vi.mock('../../src/taskpane/mailbox-adapter', ...)` with:

```typescript
vi.mock('../../src/taskpane/mailbox-adapter', () => ({
  detectAdapter: vi.fn().mockResolvedValue({ type: 'officejs' }),
  connectGraphAdapter: vi.fn(),
}));
```

And complete the corresponding import at the top of the file:

```typescript
import { detectAdapter, connectGraphAdapter } from '../../src/taskpane/mailbox-adapter';
```

- [ ] **Step 2: Write the failing tests**

Add inside `describe('ChatPanel', ...)`:

```typescript
  it('ChatPanel_WhenAdapterUnavailable_ShowsConnectButton', async () => {
    vi.mocked(detectAdapter).mockResolvedValue({ type: 'unavailable' } as never);
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() =>
      expect(screen.queryByRole('button', { name: /connect account/i })).not.toBeNull()
    );
  });

  it('ChatPanel_WhenConnectSucceeds_ShowsFullAccessBadge', async () => {
    vi.mocked(detectAdapter).mockResolvedValue({ type: 'unavailable' } as never);
    vi.mocked(connectGraphAdapter).mockResolvedValue({ type: 'graph' } as never);
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() =>
      expect(screen.queryByRole('button', { name: /connect account/i })).not.toBeNull()
    );
    fireEvent.click(screen.getByRole('button', { name: /connect account/i }));
    await waitFor(() => expect(screen.queryByText(/full access/i)).not.toBeNull());
  });

  it('ChatPanel_WhenConnectFails_ShowsError', async () => {
    vi.mocked(detectAdapter).mockResolvedValue({ type: 'unavailable' } as never);
    vi.mocked(connectGraphAdapter).mockResolvedValue({ type: 'unavailable' } as never);
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() =>
      expect(screen.queryByRole('button', { name: /connect account/i })).not.toBeNull()
    );
    fireEvent.click(screen.getByRole('button', { name: /connect account/i }));
    await waitFor(() => expect(screen.queryByText(/connection failed/i)).not.toBeNull());
  });
```

- [ ] **Step 3: Run, verify failure**

Run: `npm run test -- tests/components/ChatPanel.test.tsx -t "Connect"`
Expected: FAIL — no "Connect account" button rendered.

- [ ] **Step 4: Implement the sign-in UI in `ChatPanel.tsx`**

4a. Complete the Fluent UI import (line 2) to add `MessageBar`, `MessageBarBody`, `Spinner`:

```typescript
import { Button, Text, Tooltip, Badge, MessageBar, MessageBarBody, Spinner } from "@fluentui/react-components";
```

4b. Complete the mailbox-adapter import (line 7):

```typescript
import { detectAdapter, connectGraphAdapter } from "../mailbox-adapter";
```

4c. Add the local state after `const [toolStatus, setToolStatus] = useState<string | null>(null);`:

```typescript
  const [connecting, setConnecting] = useState(false);
  const [connectError, setConnectError] = useState<string | null>(null);
```

4d. Add the handler after the `clearChat` function:

```typescript
  async function handleConnect() {
    setConnecting(true);
    setConnectError(null);
    try {
      const next = await connectGraphAdapter(loadSettings());
      setAdapter(next);
      if (next.type !== "graph") {
        setConnectError("Connection failed. Please try again.");
      }
    } finally {
      setConnecting(false);
    }
  }
```

4e. Insert the connect banner right after the `{/* Context pill */}` block (before `{/* Message list */}`):

```tsx
      {/* Connect banner */}
      {adapter?.type === "unavailable" && (
        <div style={{ padding: "8px 12px", flexShrink: 0 }}>
          <MessageBar intent="warning">
            <MessageBarBody>
              Connect your account to search your mailbox.
              {connectError && ` ${connectError}`}
            </MessageBarBody>
            {connecting ? (
              <Spinner size="tiny" />
            ) : (
              <Button size="small" appearance="primary" onClick={() => void handleConnect()}>
                Connect account
              </Button>
            )}
          </MessageBar>
        </div>
      )}
```

- [ ] **Step 5: Run the targeted tests, verify success**

Run: `npm run test -- tests/components/ChatPanel.test.tsx -t "Connect"`
Expected: PASS (3 tests).

- [ ] **Step 6: Full suite + tsc + lint**

Run: `npm run test && npx tsc --noEmit && npm run lint`
Expected: all green, zero type errors, zero lint warnings.

- [ ] **Step 7: Commit**

```bash
git add src/taskpane/components/ChatPanel.tsx tests/components/ChatPanel.test.tsx
git commit -m "feat: inline Connect account button for unavailable mailbox state

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

## Self-Review

**Spec coverage:**
- `getGraphTokenSilent` / `getGraphTokenInteractive` / `isNaaSupported` → Task 1 (Step 4). ✓
- `detectAdapter` gated on NAA + `connectGraphAdapter` → Task 1 (Step 9). ✓
- `CONNECT_ACCOUNT_MESSAGE` reworded → Task 1 (Step 9b). ✓
- Inline Connect button + `connecting`/`connectError` states → Task 2. ✓
- `isSetSupported` mock → Task 1 (Step 1). ✓
- office-auth / detectAdapter / connectGraphAdapter / guard test #8 / ChatPanel tests → Tasks 1-2. ✓
- Error handling (interactive → null → Unavailable → message) → Task 1 (Step 9) + Task 2 (Step 4d). ✓
- Out of scope (sign-out, Settings button, manifest): not planned. ✓

**Placeholder scan:** no TBD/TODO; complete code at every step.

**Type consistency:** `getGraphTokenSilent(clientId: string): Promise<string|null>`, `getGraphTokenInteractive(clientId: string): Promise<string|null>`, `isNaaSupported(): boolean`, `detectAdapter(settings): Promise<MailboxAdapter>`, `connectGraphAdapter(settings): Promise<MailboxAdapter>` — identical between production (Task 1), consumption (Task 2), and test mocks. `adapter.type` ∈ `{graph, officejs, unavailable}` consistent with the existing badge.

**Clickable-badge note:** the spec mentioned the clickable "Not connected" badge as a secondary option; the tested action lives on the MessageBar banner. Making the badge clickable is optional and not planned (YAGNI) — the banner is enough and more visible.
