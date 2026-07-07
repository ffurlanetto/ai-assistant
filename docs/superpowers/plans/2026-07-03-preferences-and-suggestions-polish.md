# Preferences & Suggestions Polish Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Add proactive Microsoft Graph reconnection/re-consent, an editable writing-style profile in Preferences, and a refreshed QuickActions look & feel.

**Architecture:** Three independent slices. Auth capability (a `prompt` param + account-name read) lands in the `office-auth` boundary; a semantic `reconnectGraphAdapter(settings, intent)` and `getConnectedAccountName(settings)` wrap it in `mailbox-adapter` so React components never import MSAL/office-auth directly (CLAUDE.md B3). The header badge becomes a Fluent `Menu`; `SettingsPanel` gains a "Mailbox access" section and hosts a new controlled `StyleProfileEditor` component; `QuickActions` moves from flat buttons to a themed card grid via griffel `makeStyles`.

**Tech Stack:** TypeScript · React 18 · Fluent UI React v9 (`@fluentui/react-components`, `@fluentui/react-icons`) · `@azure/msal-browser` (NAA) · Vitest + React Testing Library.

## Global Constraints

- Fluent UI React **v9** only (`@fluentui/react-components`) — never v8. Wrap test renders in `<FluentProvider>`.
- **No Office.js calls inside components** — mailbox/auth access goes through `mailbox-adapter.ts` (which wraps `office-auth.ts`). Components import from `mailbox-adapter`, never `office-auth`/MSAL directly.
- Interactive MSAL calls (`acquireTokenPopup`) MUST originate from a user-gesture click handler or the popup is blocked.
- Never log secrets/PII; `office-auth` only ever logs `error.name` via `debugLog`.
- Style profile writes are byte-bounded by `MAX_STYLE_PROFILE_BYTES` (2048) — `saveStyleProfile` already enforces this and throws on overflow.
- No `manifest.json` changes (scopes `Mailbox.ReadWrite.User` already declared).
- Test naming: `[Subject]_[Scenario]_[ExpectedResult]`. Boundary modules target ≥ 80% branch coverage.
- Run the full suite with `npm run test`; type-check with `npx tsc --noEmit`; lint with `npm run lint`.

---

### Task 1: `office-auth` — interactive `prompt` + connected account name

**Files:**
- Modify: `src/taskpane/office-auth.ts` (`getGraphTokenInteractive`, add `getActiveGraphAccountName`)
- Test: `tests/office-auth.test.ts`

**Interfaces:**
- Consumes: `getMsalInstance(clientId)` (existing, private).
- Produces:
  - `getGraphTokenInteractive(clientId: string, scopes?: string[], prompt?: "select_account" | "consent" | "login"): Promise<string | null>`
  - `getActiveGraphAccountName(clientId: string): Promise<string | null>`

- [ ] **Step 1: Write the failing tests**

Add to `tests/office-auth.test.ts`. The existing `mockPca` helper only wires `acquireTokenSilent`/`acquireTokenPopup`; add a dedicated helper for account reads in the new `describe` block.

```typescript
import {
  getActiveGraphAccountName,
} from "../src/taskpane/office-auth";

describe("office-auth interactive prompt + account name", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    __resetMsalForTests();
  });

  it("GetGraphTokenInteractive_WithPrompt_PassesPromptToAcquireTokenPopup", async () => {
    const { acquireTokenPopup } = mockPca({ popup: { accessToken: "popup-token" } });
    await getGraphTokenInteractive("client-123", BASELINE_SCOPES, "select_account");
    expect(acquireTokenPopup).toHaveBeenCalledWith(
      expect.objectContaining({ scopes: BASELINE_SCOPES, prompt: "select_account" })
    );
  });

  it("GetGraphTokenInteractive_WithoutPrompt_OmitsPromptField", async () => {
    const { acquireTokenPopup } = mockPca({ popup: { accessToken: "popup-token" } });
    await getGraphTokenInteractive("client-123");
    const arg = acquireTokenPopup.mock.calls[0][0];
    expect(arg).not.toHaveProperty("prompt");
  });

  it("GetActiveGraphAccountName_WhenAccountExists_ReturnsUsername", async () => {
    const getAllAccounts = vi.fn(() => [{ username: "user@corp.com" }]);
    vi.mocked(createNestablePublicClientApplication).mockResolvedValue({
      acquireTokenSilent: vi.fn(),
      acquireTokenPopup: vi.fn(),
      getAllAccounts,
    } as never);
    const name = await getActiveGraphAccountName("client-123");
    expect(name).toBe("user@corp.com");
  });

  it("GetActiveGraphAccountName_WhenNoAccounts_ReturnsNull", async () => {
    vi.mocked(createNestablePublicClientApplication).mockResolvedValue({
      acquireTokenSilent: vi.fn(),
      acquireTokenPopup: vi.fn(),
      getAllAccounts: vi.fn(() => []),
    } as never);
    const name = await getActiveGraphAccountName("client-123");
    expect(name).toBeNull();
  });

  it("GetActiveGraphAccountName_WithEmptyClientId_ReturnsNull", async () => {
    const name = await getActiveGraphAccountName("");
    expect(name).toBeNull();
  });
});
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `npm run test -- tests/office-auth.test.ts`
Expected: FAIL — `getActiveGraphAccountName` is not exported; the prompt test fails because `prompt` isn't forwarded.

- [ ] **Step 3: Implement**

In `src/taskpane/office-auth.ts`, replace the body of `getGraphTokenInteractive` and add the new function. Update the signature to accept `prompt`:

```typescript
export async function getGraphTokenInteractive(
  clientId: string,
  scopes: string[] = BASELINE_SCOPES,
  prompt?: "select_account" | "consent" | "login"
): Promise<string | null> {
  if (!clientId) {
    return null;
  }
  try {
    const pca = await getMsalInstance(clientId);
    const request: { scopes: string[]; prompt?: string } = { scopes };
    // Only set `prompt` when asked — an undefined prompt must not appear in the
    // request (MSAL treats a present-but-undefined prompt differently from an
    // absent one, and existing connect/elevate flows rely on the default).
    if (prompt) {
      request.prompt = prompt;
    }
    const result = await pca.acquireTokenPopup(request);
    debugLog("auth:popup", "token acquired");
    return result.accessToken;
  } catch (error) {
    debugLog("auth:popup-failed", error instanceof Error ? error.name : "unknown");
    return null;
  }
}

/**
 * Best-effort read of the signed-in account's username (email) for display in
 * the UI (header account menu, Settings mailbox section). Never throws and
 * never triggers auth — returns null when no client id, no cached account, or
 * MSAL isn't ready. `username` is shown to the user only, never logged (A5).
 */
export async function getActiveGraphAccountName(clientId: string): Promise<string | null> {
  if (!clientId) {
    return null;
  }
  try {
    const pca = await getMsalInstance(clientId);
    return pca.getAllAccounts()[0]?.username ?? null;
  } catch {
    return null;
  }
}
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `npm run test -- tests/office-auth.test.ts`
Expected: PASS (existing tests still green — the new `prompt` param is optional and defaults preserve behavior).

- [ ] **Step 5: Commit**

```bash
git add src/taskpane/office-auth.ts tests/office-auth.test.ts
git commit -m "feat(auth): support interactive prompt and read active account name

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

### Task 2: `mailbox-adapter` — semantic reconnect + connected account name

**Files:**
- Modify: `src/taskpane/mailbox-adapter.ts`
- Test: `tests/mailbox-adapter.test.ts`

**Interfaces:**
- Consumes: `getGraphTokenInteractive(clientId, scopes, prompt)`, `getActiveGraphAccountName(clientId)` (Task 1), `BASELINE_SCOPES`, `FEATURE_SCOPES`, `GRAPH_CLIENT_ID`, `GraphAdapter`, `UnavailableMailboxAdapter` (existing).
- Produces:
  - `type ReconnectIntent = "switch_account" | "expand_permissions"`
  - `reconnectGraphAdapter(settings: AddinSettings, intent: ReconnectIntent): Promise<MailboxAdapter>`
  - `getConnectedAccountName(settings: AddinSettings): Promise<string | null>`

The `intent` enum keeps `FEATURE_SCOPES`/prompt strings inside the boundary — components pass a semantic intent, never raw scopes.

- [ ] **Step 1: Write the failing tests**

Add to `tests/mailbox-adapter.test.ts`. It already mocks `../src/taskpane/office-auth` (see file top) with `getGraphTokenInteractive: vi.fn()`. Add `getActiveGraphAccountName` to that mock's returned object (edit the existing `vi.mock` factory to include `getActiveGraphAccountName: vi.fn()`), then import the new symbols.

```typescript
// Add to the existing imports from mailbox-adapter:
//   reconnectGraphAdapter, getConnectedAccountName
// Add to the existing imports from office-auth:
//   getActiveGraphAccountName
// Add to the existing vi.mock("../src/taskpane/office-auth", ...) factory return:
//   getActiveGraphAccountName: vi.fn(),

describe("reconnectGraphAdapter", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    configMock.GRAPH_CLIENT_ID = "";
  });

  it("ReconnectGraphAdapter_SwitchAccount_UsesSelectAccountPromptAndBaselineScopes", async () => {
    vi.mocked(getGraphTokenInteractive).mockResolvedValue("fresh-token");
    const adapter = await reconnectGraphAdapter(
      { ...BASE_SETTINGS, graphClientId: "cid" },
      "switch_account"
    );
    expect(adapter.type).toBe("graph");
    expect(getGraphTokenInteractive).toHaveBeenCalledWith(
      "cid",
      ["Mail.Read", "User.Read"],
      "select_account"
    );
  });

  it("ReconnectGraphAdapter_ExpandPermissions_UsesConsentPromptAndMailReadWrite", async () => {
    vi.mocked(getGraphTokenInteractive).mockResolvedValue("fresh-token");
    await reconnectGraphAdapter({ ...BASE_SETTINGS, graphClientId: "cid" }, "expand_permissions");
    expect(getGraphTokenInteractive).toHaveBeenCalledWith(
      "cid",
      ["Mail.Read", "User.Read", "Mail.ReadWrite"],
      "consent"
    );
  });

  it("ReconnectGraphAdapter_WhenTokenNull_ReturnsUnavailable", async () => {
    vi.mocked(getGraphTokenInteractive).mockResolvedValue(null);
    const adapter = await reconnectGraphAdapter(
      { ...BASE_SETTINGS, graphClientId: "cid" },
      "switch_account"
    );
    expect(adapter.type).toBe("unavailable");
  });
});

describe("getConnectedAccountName", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    configMock.GRAPH_CLIENT_ID = "";
  });

  it("GetConnectedAccountName_DelegatesToAuthWithResolvedClientId", async () => {
    vi.mocked(getActiveGraphAccountName).mockResolvedValue("user@corp.com");
    const name = await getConnectedAccountName({ ...BASE_SETTINGS, graphClientId: "cid" });
    expect(name).toBe("user@corp.com");
    expect(getActiveGraphAccountName).toHaveBeenCalledWith("cid");
  });
});
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `npm run test -- tests/mailbox-adapter.test.ts`
Expected: FAIL — `reconnectGraphAdapter` / `getConnectedAccountName` not exported.

- [ ] **Step 3: Implement**

In `src/taskpane/mailbox-adapter.ts`: add `getActiveGraphAccountName` to the existing import from `./office-auth`, then append these exports near `elevateGraphAdapter`:

```typescript
/**
 * A user-initiated reconnection intent, mapped here (inside the boundary) to
 * the MSAL prompt + scope set it needs, so React components pass a semantic
 * choice and never touch FEATURE_SCOPES/prompt strings directly (CLAUDE.md B3):
 *  - "switch_account"     → account picker, baseline scopes only.
 *  - "expand_permissions" → re-consent screen requesting Mail.ReadWrite.
 */
export type ReconnectIntent = "switch_account" | "expand_permissions";

/**
 * Interactive Graph reconnection for an already-connected (or limited) account.
 * Call ONLY from a user-gesture handler. Returns a fresh GraphAdapter on
 * success, else UnavailableMailboxAdapter — never throws.
 */
export async function reconnectGraphAdapter(
  settings: AddinSettings,
  intent: ReconnectIntent
): Promise<MailboxAdapter> {
  const clientId = settings.graphClientId || GRAPH_CLIENT_ID;
  const prompt = intent === "expand_permissions" ? "consent" : "select_account";
  const scopes =
    intent === "expand_permissions"
      ? Array.from(new Set([...BASELINE_SCOPES, ...FEATURE_SCOPES.mailReadWrite]))
      : BASELINE_SCOPES;
  const token = await getGraphTokenInteractive(clientId, scopes, prompt);
  if (token) {
    debugLog("adapter", `graph (reconnected: ${intent})`);
    return new GraphAdapter(`Bearer ${token}`, clientId);
  }
  debugLog("adapter", "unavailable (reconnect failed)");
  return new UnavailableMailboxAdapter();
}

/**
 * Best-effort display name (email) of the connected Graph account, or null.
 * Wraps {@link getActiveGraphAccountName} so components stay off the auth layer.
 */
export async function getConnectedAccountName(settings: AddinSettings): Promise<string | null> {
  const clientId = settings.graphClientId || GRAPH_CLIENT_ID;
  return getActiveGraphAccountName(clientId);
}
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `npm run test -- tests/mailbox-adapter.test.ts`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/taskpane/mailbox-adapter.ts tests/mailbox-adapter.test.ts
git commit -m "feat(mailbox): semantic reconnect intent and connected-account name

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

### Task 3: `ChatPanel` — account menu on the status badge

**Files:**
- Modify: `src/taskpane/components/ChatPanel.tsx`
- Test: `tests/components/ChatPanel.test.tsx`

**Interfaces:**
- Consumes: `reconnectGraphAdapter(settings, intent)`, `getConnectedAccountName(settings)` (Task 2), `resolveSettings(policy)`, `getEmailContext()` (existing).
- Produces: no new exports — UI behavior only.

- [ ] **Step 1: Write the failing tests**

First extend the `vi.mock('../../src/taskpane/mailbox-adapter', ...)` factory at the top of `tests/components/ChatPanel.test.tsx` to add the two new mocks and make `detectAdapter` resolve a graph adapter for the menu tests:

```typescript
vi.mock('../../src/taskpane/mailbox-adapter', () => ({
  detectAdapter: vi.fn().mockResolvedValue({ type: 'graph' }),
  connectGraphAdapter: vi.fn(),
  elevateGraphAdapter: vi.fn(),
  reconnectGraphAdapter: vi.fn().mockResolvedValue({ type: 'graph' }),
  getConnectedAccountName: vi.fn().mockResolvedValue('user@corp.com'),
  isGraphConsentError: vi.fn(() => false),
  getConsentScopes: vi.fn(() => []),
}));
```

Then add tests (import `reconnectGraphAdapter`, `getConnectedAccountName` from the mocked module):

```typescript
import {
  reconnectGraphAdapter,
  getConnectedAccountName,
} from '../../src/taskpane/mailbox-adapter';

function wrap(ui: React.ReactElement) {
  return render(<FluentProvider theme={bnpLightTheme}>{ui}</FluentProvider>);
}

it('ChatPanel_WhenConnected_BadgeMenuOffersSwitchAndExpand', async () => {
  wrap(<ChatPanel onSettings={vi.fn()} />);
  const trigger = await screen.findByRole('button', { name: /account menu/i });
  fireEvent.click(trigger);
  expect(await screen.findByRole('menuitem', { name: /switch account/i })).not.toBeNull();
  expect(screen.getByRole('menuitem', { name: /grant more permissions/i })).not.toBeNull();
  expect(screen.getByRole('menuitem', { name: /manage in settings/i })).not.toBeNull();
});

it('ChatPanel_WhenSwitchAccountClicked_CallsReconnectWithSwitchIntent', async () => {
  wrap(<ChatPanel onSettings={vi.fn()} />);
  fireEvent.click(await screen.findByRole('button', { name: /account menu/i }));
  fireEvent.click(await screen.findByRole('menuitem', { name: /switch account/i }));
  await waitFor(() =>
    expect(reconnectGraphAdapter).toHaveBeenCalledWith(expect.anything(), 'switch_account')
  );
});

it('ChatPanel_WhenGrantMoreClicked_CallsReconnectWithExpandIntent', async () => {
  wrap(<ChatPanel onSettings={vi.fn()} />);
  fireEvent.click(await screen.findByRole('button', { name: /account menu/i }));
  fireEvent.click(await screen.findByRole('menuitem', { name: /grant more permissions/i }));
  await waitFor(() =>
    expect(reconnectGraphAdapter).toHaveBeenCalledWith(expect.anything(), 'expand_permissions')
  );
});

it('ChatPanel_WhenManageInSettingsClicked_CallsOnSettings', async () => {
  const onSettings = vi.fn();
  wrap(<ChatPanel onSettings={onSettings} />);
  fireEvent.click(await screen.findByRole('button', { name: /account menu/i }));
  fireEvent.click(await screen.findByRole('menuitem', { name: /manage in settings/i }));
  expect(onSettings).toHaveBeenCalled();
});
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `npm run test -- tests/components/ChatPanel.test.tsx`
Expected: FAIL — no "Account menu" trigger / menu items exist yet.

- [ ] **Step 3: Implement**

In `src/taskpane/components/ChatPanel.tsx`:

3a. Extend the Fluent import to add the Menu primitives, and mailbox-adapter import to add the new functions:

```typescript
import {
  Button,
  Text,
  Tooltip,
  Badge,
  MessageBar,
  MessageBarBody,
  Spinner,
  Dropdown,
  Option,
  Menu,
  MenuTrigger,
  MenuPopover,
  MenuList,
  MenuItem,
  MenuGroupHeader,
  tokens,
} from "@fluentui/react-components";
```

```typescript
import {
  detectAdapter,
  connectGraphAdapter,
  elevateGraphAdapter,
  reconnectGraphAdapter,
  getConnectedAccountName,
  isGraphConsentError,
  getConsentScopes,
} from "../mailbox-adapter";
import type { MailboxAdapter, ReconnectIntent } from "../mailbox-adapter";
```

3b. Add state near the other `useState` hooks:

```typescript
  const [reconnecting, setReconnecting] = useState(false);
  const [accountName, setAccountName] = useState<string | null>(null);
```

3c. In the mount `useEffect` (the one that calls `detectAdapter`), after `setAdapter(det)` resolves, load the account name. Replace the `.then` body:

```typescript
    void Promise.all([detectAdapter(resolveSettings(policy)), getEmailContext()]).then(
      ([det, ctx]) => {
        setAdapter(det);
        setEmailContext(ctx);
        if (det.type === "graph") {
          void getConnectedAccountName(resolveSettings(policy)).then(setAccountName);
        }
      }
    );
```

3d. Add the reconnect handler next to `handleConnect`:

```typescript
  /**
   * Proactive reconnection from the header account menu. `switch_account` opens
   * the account picker; `expand_permissions` re-consents for Mail.ReadWrite.
   * Runs from the menu-item click (a user gesture), as MSAL requires. Degrades
   * to an error message rather than a stuck spinner.
   */
  async function handleReconnect(intent: ReconnectIntent) {
    setReconnecting(true);
    setConnectError(null);
    try {
      const next = await reconnectGraphAdapter(resolveSettings(policy), intent);
      setAdapter(next);
      if (next.type === "graph") {
        setNeedsConsent(false);
        const [ctx, name] = await Promise.all([
          getEmailContext(),
          getConnectedAccountName(resolveSettings(policy)),
        ]);
        setEmailContext(ctx);
        setAccountName(name);
      } else {
        setConnectError("Reconnection failed. Please try again.");
      }
    } catch {
      setConnectError("Reconnection failed. Please try again.");
    } finally {
      setReconnecting(false);
    }
  }
```

3e. Replace the header badge block (the `{adapter && (<Badge ...>...</Badge>)}` region) with a menu when connected/limited, keeping the click-to-connect badge only for `unavailable`:

```tsx
          {adapter && adapter.type !== "unavailable" && (
            <Menu>
              <MenuTrigger disableButtonEnhancement>
                <button
                  type="button"
                  aria-label="Account menu"
                  style={{ background: "none", border: "none", padding: 0, cursor: "pointer" }}
                >
                  {reconnecting ? (
                    <Spinner size="tiny" />
                  ) : (
                    <Badge color={adapter.type === "graph" ? "success" : "warning"} appearance="tint" size="medium">
                      {adapter.type === "graph" ? "Full access" : "Limited access"}
                    </Badge>
                  )}
                </button>
              </MenuTrigger>
              <MenuPopover>
                <MenuList>
                  {accountName && <MenuGroupHeader>{accountName}</MenuGroupHeader>}
                  <MenuItem onClick={() => void handleReconnect("switch_account")}>
                    Switch account
                  </MenuItem>
                  <MenuItem onClick={() => void handleReconnect("expand_permissions")}>
                    Grant more permissions
                  </MenuItem>
                  <MenuItem onClick={onSettings}>Manage in Settings</MenuItem>
                </MenuList>
              </MenuPopover>
            </Menu>
          )}
          {adapter?.type === "unavailable" && (
            <Badge
              color="danger"
              appearance="tint"
              size="medium"
              role="button"
              tabIndex={0}
              onClick={() => void handleConnect()}
              onKeyDown={(e: React.KeyboardEvent) => {
                if (e.key === "Enter" || e.key === " ") {
                  e.preventDefault();
                  void handleConnect();
                }
              }}
              style={{ cursor: "pointer" }}
              aria-label="Not connected. Click to connect your account."
            >
              Not connected
            </Badge>
          )}
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `npm run test -- tests/components/ChatPanel.test.tsx`
Expected: PASS. If a pre-existing badge test asserted the old single-click behavior on a connected badge, update it to the new menu interaction.

- [ ] **Step 5: Commit**

```bash
git add src/taskpane/components/ChatPanel.tsx tests/components/ChatPanel.test.tsx
git commit -m "feat(chat): account menu on status badge for proactive Graph reconnect

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

### Task 4: `SettingsPanel` — "Mailbox access" section

**Files:**
- Modify: `src/taskpane/components/SettingsPanel.tsx`
- Test: `tests/components/SettingsPanel.test.tsx`

**Interfaces:**
- Consumes: `reconnectGraphAdapter(settings, intent)`, `getConnectedAccountName(settings)` (Task 2), `loadSettings()` (existing).
- Produces: no new exports.

Scope note: the design listed three buttons; the two `ReconnectIntent` values cover them, so this ships **Switch account** + **Re-grant permissions** plus the connected-account display. The existing **Graph client ID** field moves under this section.

- [ ] **Step 1: Write the failing tests**

Add a mailbox-adapter mock to `tests/components/SettingsPanel.test.tsx` (it has none today) and extend the `settings` mock so style-profile reads/writes don't hit the un-callback'd Office mock:

```typescript
vi.mock('../../src/taskpane/mailbox-adapter', () => ({
  reconnectGraphAdapter: vi.fn().mockResolvedValue({ type: 'graph' }),
  getConnectedAccountName: vi.fn().mockResolvedValue('user@corp.com'),
}));

// extend the existing settings mock factory return with:
//   loadStyleProfile: vi.fn(() => null),
//   saveStyleProfile: vi.fn().mockResolvedValue(undefined),

import { reconnectGraphAdapter, getConnectedAccountName } from '../../src/taskpane/mailbox-adapter';
```

Tests:

```typescript
it('SettingsPanel_WhenRendered_ShowsMailboxAccessSection', async () => {
  render(<SettingsPanel onSave={onSave} onClose={onClose} />);
  expect(await screen.findByText(/mailbox access/i)).not.toBeNull();
  expect(screen.getByRole('button', { name: /switch account/i })).not.toBeNull();
  expect(screen.getByRole('button', { name: /re-grant permissions/i })).not.toBeNull();
});

it('SettingsPanel_WhenConnected_ShowsAccountName', async () => {
  vi.mocked(getConnectedAccountName).mockResolvedValue('user@corp.com');
  render(<SettingsPanel onSave={onSave} onClose={onClose} />);
  expect(await screen.findByText('user@corp.com')).not.toBeNull();
});

it('SettingsPanel_WhenSwitchAccountClicked_CallsReconnectSwitch', async () => {
  render(<SettingsPanel onSave={onSave} onClose={onClose} />);
  fireEvent.click(await screen.findByRole('button', { name: /switch account/i }));
  await waitFor(() =>
    expect(reconnectGraphAdapter).toHaveBeenCalledWith(expect.anything(), 'switch_account')
  );
});

it('SettingsPanel_WhenRegrantClicked_CallsReconnectExpand', async () => {
  render(<SettingsPanel onSave={onSave} onClose={onClose} />);
  fireEvent.click(await screen.findByRole('button', { name: /re-grant permissions/i }));
  await waitFor(() =>
    expect(reconnectGraphAdapter).toHaveBeenCalledWith(expect.anything(), 'expand_permissions')
  );
});
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `npm run test -- tests/components/SettingsPanel.test.tsx`
Expected: FAIL — no "Mailbox access" section / buttons.

- [ ] **Step 3: Implement**

In `src/taskpane/components/SettingsPanel.tsx`:

3a. Add imports:

```typescript
import { reconnectGraphAdapter, getConnectedAccountName } from '../mailbox-adapter';
import type { ReconnectIntent } from '../mailbox-adapter';
```

3b. Add state + effect + handler inside the component:

```typescript
  const [accountName, setAccountName] = useState<string | null>(null);
  const [reconnecting, setReconnecting] = useState(false);

  useEffect(() => {
    let cancelled = false;
    void getConnectedAccountName(loadSettings()).then((name) => {
      if (!cancelled) setAccountName(name);
    });
    return () => {
      cancelled = true;
    };
  }, []);

  async function handleReconnect(intent: ReconnectIntent) {
    setReconnecting(true);
    try {
      await reconnectGraphAdapter(loadSettings(), intent);
      setAccountName(await getConnectedAccountName(loadSettings()));
    } finally {
      setReconnecting(false);
    }
  }
```

3c. Replace the existing **Graph client ID** `<Field>` block with a "Mailbox access" section that wraps it plus the account controls (place it where the Graph client ID field currently sits):

```tsx
      <div style={{ marginTop: '16px' }}>
        <h3>Mailbox access</h3>
        {accountName ? (
          <Text size={200} style={{ opacity: 0.8 }}>Connected as {accountName}</Text>
        ) : (
          <Text size={200} style={{ opacity: 0.8 }}>No account connected</Text>
        )}
        <div style={{ display: 'flex', gap: '8px', marginTop: '8px' }}>
          {reconnecting ? (
            <Spinner size="small" />
          ) : (
            <>
              <Button onClick={() => void handleReconnect('switch_account')}>
                Switch account
              </Button>
              <Button onClick={() => void handleReconnect('expand_permissions')}>
                Re-grant permissions
              </Button>
            </>
          )}
        </div>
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
```

Add `Text` to the existing `@fluentui/react-components` import in this file.

- [ ] **Step 4: Run tests to verify they pass**

Run: `npm run test -- tests/components/SettingsPanel.test.tsx`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/taskpane/components/SettingsPanel.tsx tests/components/SettingsPanel.test.tsx
git commit -m "feat(settings): mailbox access section with reconnect controls

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

### Task 5: `StyleProfileEditor` component

**Files:**
- Create: `src/taskpane/components/StyleProfileEditor.tsx`
- Test: `tests/components/StyleProfileEditor.test.tsx`

**Interfaces:**
- Consumes: `StyleProfile`, `MAX_STYLE_PROFILE_BYTES` (from `../settings`).
- Produces:
  - `export interface StyleProfileEditorProps { value: StyleProfile | null; onChange: (profile: StyleProfile) => void; }`
  - `export function StyleProfileEditor(props: StyleProfileEditorProps): JSX.Element`

Controlled component: the parent (`SettingsPanel`, Task 6) owns the profile state and persists it.

- [ ] **Step 1: Write the failing tests**

Create `tests/components/StyleProfileEditor.test.tsx`:

```typescript
import React from 'react';
import { describe, it, expect, vi } from 'vitest';
import { render, screen, fireEvent } from '@testing-library/react';
import { FluentProvider, webLightTheme } from '@fluentui/react-components';
import { StyleProfileEditor } from '../../src/taskpane/components/StyleProfileEditor';
import type { StyleProfile } from '../../src/taskpane/settings';

const PROFILE: StyleProfile = {
  tone: 'Formal',
  length: 'Short',
  greeting: 'Hi',
  signature: 'Best',
  language: 'English',
  dosAndDonts: ['Be concise'],
};

function wrap(ui: React.ReactElement) {
  return render(<FluentProvider theme={webLightTheme}>{ui}</FluentProvider>);
}

describe('StyleProfileEditor', () => {
  it('StyleProfileEditor_WithProfile_RendersFieldValues', () => {
    wrap(<StyleProfileEditor value={PROFILE} onChange={vi.fn()} />);
    expect((screen.getByLabelText(/greeting/i) as HTMLInputElement).value).toBe('Hi');
    expect(screen.getByText('Be concise')).not.toBeNull();
  });

  it('StyleProfileEditor_WhenGreetingEdited_CallsOnChange', () => {
    const onChange = vi.fn();
    wrap(<StyleProfileEditor value={PROFILE} onChange={onChange} />);
    fireEvent.change(screen.getByLabelText(/greeting/i), { target: { value: 'Hello' } });
    expect(onChange).toHaveBeenCalledWith(expect.objectContaining({ greeting: 'Hello' }));
  });

  it('StyleProfileEditor_WhenRuleAdded_CallsOnChangeWithAppendedRule', () => {
    const onChange = vi.fn();
    wrap(<StyleProfileEditor value={PROFILE} onChange={onChange} />);
    fireEvent.change(screen.getByLabelText(/new rule/i), { target: { value: 'No jargon' } });
    fireEvent.click(screen.getByRole('button', { name: /add rule/i }));
    expect(onChange).toHaveBeenCalledWith(
      expect.objectContaining({ dosAndDonts: ['Be concise', 'No jargon'] })
    );
  });

  it('StyleProfileEditor_WhenRuleRemoved_CallsOnChangeWithoutRule', () => {
    const onChange = vi.fn();
    wrap(<StyleProfileEditor value={PROFILE} onChange={onChange} />);
    fireEvent.click(screen.getByRole('button', { name: /remove be concise/i }));
    expect(onChange).toHaveBeenCalledWith(expect.objectContaining({ dosAndDonts: [] }));
  });

  it('StyleProfileEditor_WhenOverBudget_ShowsError', () => {
    const huge: StyleProfile = { ...PROFILE, signature: 'x'.repeat(3000) };
    wrap(<StyleProfileEditor value={huge} onChange={vi.fn()} />);
    expect(screen.getByText(/too large/i)).not.toBeNull();
  });

  it('StyleProfileEditor_WithNullValue_RendersEmptyEditor', () => {
    wrap(<StyleProfileEditor value={null} onChange={vi.fn()} />);
    expect((screen.getByLabelText(/greeting/i) as HTMLInputElement).value).toBe('');
  });
});
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `npm run test -- tests/components/StyleProfileEditor.test.tsx`
Expected: FAIL — module does not exist.

- [ ] **Step 3: Implement**

Create `src/taskpane/components/StyleProfileEditor.tsx`:

```tsx
import React, { useState } from "react";
import {
  Button,
  Dropdown,
  Field,
  Input,
  MessageBar,
  MessageBarBody,
  Option,
  Text,
  Textarea,
} from "@fluentui/react-components";
import { Add16Regular, Dismiss16Regular } from "@fluentui/react-icons";
import type { StyleProfile } from "../settings";
import { MAX_STYLE_PROFILE_BYTES } from "../settings";

const EMPTY_PROFILE: StyleProfile = {
  tone: "",
  length: "",
  greeting: "",
  signature: "",
  language: "",
  dosAndDonts: [],
};

const TONE_OPTIONS = ["Neutral", "Formal", "Friendly"];
const LENGTH_OPTIONS = ["Short", "Medium", "Detailed"];

export interface StyleProfileEditorProps {
  /** Current profile, or null when none has been saved yet (renders empty). */
  value: StyleProfile | null;
  /** Called with the full next profile on every edit — parent owns persistence. */
  onChange: (profile: StyleProfile) => void;
}

/**
 * Controlled editor for the persistent {@link StyleProfile}. Emits the whole
 * next profile on each change; the parent (SettingsPanel) holds state and saves
 * via `saveStyleProfile` (which enforces the byte budget). Shows a live byte
 * count and a budget error so the user is warned before a save can fail.
 */
export function StyleProfileEditor({ value, onChange }: StyleProfileEditorProps): JSX.Element {
  const profile = value ?? EMPTY_PROFILE;
  const [newRule, setNewRule] = useState("");

  const byteLength = new TextEncoder().encode(JSON.stringify(profile)).length;
  const overBudget = byteLength > MAX_STYLE_PROFILE_BYTES;

  const update = (patch: Partial<StyleProfile>) => onChange({ ...profile, ...patch });

  const addRule = () => {
    const trimmed = newRule.trim();
    if (!trimmed) return;
    update({ dosAndDonts: [...profile.dosAndDonts, trimmed] });
    setNewRule("");
  };

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
      <Field label="Tone">
        <Dropdown
          aria-label="Tone"
          placeholder="Select a tone"
          value={profile.tone}
          selectedOptions={profile.tone ? [profile.tone] : []}
          onOptionSelect={(_, d) => update({ tone: (d.optionValue as string) ?? "" })}
        >
          {TONE_OPTIONS.map((t) => (
            <Option key={t} value={t}>
              {t}
            </Option>
          ))}
        </Dropdown>
      </Field>
      <Field label="Length">
        <Dropdown
          aria-label="Length"
          placeholder="Select a length"
          value={profile.length}
          selectedOptions={profile.length ? [profile.length] : []}
          onOptionSelect={(_, d) => update({ length: (d.optionValue as string) ?? "" })}
        >
          {LENGTH_OPTIONS.map((l) => (
            <Option key={l} value={l}>
              {l}
            </Option>
          ))}
        </Dropdown>
      </Field>
      <Field label="Greeting">
        <Input value={profile.greeting} onChange={(_, d) => update({ greeting: d.value })} />
      </Field>
      <Field label="Signature">
        <Textarea value={profile.signature} onChange={(_, d) => update({ signature: d.value })} />
      </Field>
      <Field label="Language">
        <Input value={profile.language} onChange={(_, d) => update({ language: d.value })} />
      </Field>
      <Field label="Do's and don'ts">
        <div style={{ display: "flex", flexDirection: "column", gap: 4 }}>
          {profile.dosAndDonts.map((rule, i) => (
            <div key={`${rule}-${i}`} style={{ display: "flex", alignItems: "center", gap: 4 }}>
              <Text style={{ flex: 1 }}>{rule}</Text>
              <Button
                size="small"
                appearance="subtle"
                icon={<Dismiss16Regular />}
                aria-label={`Remove ${rule}`}
                onClick={() => update({ dosAndDonts: profile.dosAndDonts.filter((_, j) => j !== i) })}
              />
            </div>
          ))}
          <div style={{ display: "flex", gap: 4 }}>
            <Input
              aria-label="New rule"
              placeholder="Add a rule…"
              value={newRule}
              onChange={(_, d) => setNewRule(d.value)}
              onKeyDown={(e) => {
                if (e.key === "Enter") {
                  e.preventDefault();
                  addRule();
                }
              }}
            />
            <Button size="small" icon={<Add16Regular />} aria-label="Add rule" onClick={addRule}>
              Add
            </Button>
          </div>
        </div>
      </Field>
      <Text size={100} style={{ opacity: 0.7 }}>
        {byteLength} / {MAX_STYLE_PROFILE_BYTES} bytes
      </Text>
      {overBudget && (
        <MessageBar intent="error">
          <MessageBarBody>Writing style is too large. Please shorten it.</MessageBarBody>
        </MessageBar>
      )}
    </div>
  );
}
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `npm run test -- tests/components/StyleProfileEditor.test.tsx`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/taskpane/components/StyleProfileEditor.tsx tests/components/StyleProfileEditor.test.tsx
git commit -m "feat(settings): editable writing-style profile component

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

### Task 6: Wire `StyleProfileEditor` into `SettingsPanel` and persist on Save

**Files:**
- Modify: `src/taskpane/components/SettingsPanel.tsx`
- Test: `tests/components/SettingsPanel.test.tsx`

**Interfaces:**
- Consumes: `loadStyleProfile()`, `saveStyleProfile(profile)`, `StyleProfile` (from `../settings`); `StyleProfileEditor` (Task 5).
- Produces: no new exports.

- [ ] **Step 1: Write the failing tests**

The settings mock already exposes `loadStyleProfile`/`saveStyleProfile` (added in Task 4, Step 1). Import them and add:

```typescript
import { loadStyleProfile, saveStyleProfile } from '../../src/taskpane/settings';

it('SettingsPanel_WhenRendered_ShowsWritingStyleSection', async () => {
  vi.mocked(loadStyleProfile).mockReturnValue({
    tone: 'Formal', length: 'Short', greeting: 'Hi', signature: 'Best',
    language: 'English', dosAndDonts: [],
  });
  render(<SettingsPanel onSave={onSave} onClose={onClose} />);
  expect(await screen.findByText(/writing style/i)).not.toBeNull();
});

it('SettingsPanel_WhenSaved_PersistsStyleProfile', async () => {
  vi.mocked(loadStyleProfile).mockReturnValue({
    tone: 'Formal', length: 'Short', greeting: 'Hi', signature: 'Best',
    language: 'English', dosAndDonts: [],
  });
  render(<SettingsPanel onSave={onSave} onClose={onClose} />);
  fireEvent.change(await screen.findByLabelText(/greeting/i), { target: { value: 'Hello' } });
  fireEvent.click(screen.getByRole('button', { name: /^save$/i }));
  await waitFor(() =>
    expect(saveStyleProfile).toHaveBeenCalledWith(expect.objectContaining({ greeting: 'Hello' }))
  );
});

it('SettingsPanel_WhenStyleProfileTooLarge_ShowsError', async () => {
  vi.mocked(loadStyleProfile).mockReturnValue({
    tone: '', length: '', greeting: '', signature: '',
    language: '', dosAndDonts: [],
  });
  vi.mocked(saveStyleProfile).mockRejectedValueOnce(new Error('Style profile exceeds the 2048-byte limit (3000 bytes).'));
  render(<SettingsPanel onSave={onSave} onClose={onClose} />);
  fireEvent.click(screen.getByRole('button', { name: /^save$/i }));
  expect(await screen.findByText(/2048-byte limit/i)).not.toBeNull();
});
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `npm run test -- tests/components/SettingsPanel.test.tsx`
Expected: FAIL — no "Writing style" section; Save doesn't call `saveStyleProfile`.

- [ ] **Step 3: Implement**

In `src/taskpane/components/SettingsPanel.tsx`:

3a. Extend imports:

```typescript
import { AddinSettings, StyleProfile, isValidBaseUrl, loadSettings, saveSettings, loadStyleProfile, saveStyleProfile } from '../settings';
import { StyleProfileEditor } from './StyleProfileEditor';
```

3b. Add state:

```typescript
  const [styleProfile, setStyleProfile] = useState<StyleProfile | null>(() => loadStyleProfile());
```

3c. In `handleSave`, after the successful `await saveSettings(toSave);` and before `onSave();`, persist the profile (only if the user has one). Replace the `try` body:

```typescript
    try {
      await saveSettings(toSave);
      if (styleProfile) {
        // Budget is enforced inside saveStyleProfile; surface its error without
        // losing the just-saved provider settings.
        await saveStyleProfile(styleProfile);
      }
      onSave();
    } catch (e) {
      setError(e instanceof Error ? e.message : 'Failed to save settings');
    } finally {
      setSaving(false);
    }
```

3d. Render the section (place after the "Mailbox access" block, before the Save/Cancel buttons):

```tsx
      <div style={{ marginTop: '16px' }}>
        <h3>Writing style</h3>
        <StyleProfileEditor value={styleProfile} onChange={setStyleProfile} />
      </div>
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `npm run test -- tests/components/SettingsPanel.test.tsx`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add src/taskpane/components/SettingsPanel.tsx tests/components/SettingsPanel.test.tsx
git commit -m "feat(settings): edit and persist writing-style profile in preferences

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

### Task 7: `QuickActions` — themed card grid

**Files:**
- Modify: `src/taskpane/components/QuickActions.tsx`
- Test: `tests/components/QuickActions.test.tsx`

**Interfaces:**
- Consumes: `EmailContext` (existing). Props unchanged: `{ emailContext, onAction, disabled }`.
- Produces: no signature change.

The prompts and accessible labels are unchanged, so the existing tests keep passing. Only presentation changes: 2-column card grid, per-action icon, hover elevation via griffel `makeStyles`, theme-token colors.

- [ ] **Step 1: Write the failing test (new behavior)**

Add to `tests/components/QuickActions.test.tsx`:

```typescript
it('QuickActions_RendersAnIconAndLabelForEachAction', () => {
  wrap(<QuickActions emailContext={EMAIL_CTX} onAction={vi.fn()} disabled={false} />);
  // Four action buttons, each still resolvable by its label text.
  ['summarize', 'draft reply', 'suggest folder', 'suggest tags'].forEach((name) => {
    expect(screen.getByRole('button', { name: new RegExp(name, 'i') })).not.toBeNull();
  });
});
```

(The file already has a `wrap` helper and `EMAIL_CTX`.)

- [ ] **Step 2: Run tests to verify current suite state**

Run: `npm run test -- tests/components/QuickActions.test.tsx`
Expected: PASS for existing tests + the new one (it asserts the same accessible names). This new test guards that the redesign keeps names intact; run it before refactor to confirm the baseline, then again after Step 3.

- [ ] **Step 3: Implement the redesign**

Replace the entire contents of `src/taskpane/components/QuickActions.tsx`:

```tsx
import React from "react";
import { Tooltip, makeStyles, shorthands, tokens } from "@fluentui/react-components";
import {
  TextBulletListSquare24Regular,
  MailEdit24Regular,
  Folder24Regular,
  Tag24Regular,
} from "@fluentui/react-icons";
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
    Icon: TextBulletListSquare24Regular,
  },
  {
    label: "Draft Reply",
    prompt: "Please draft a professional reply to this email.",
    Icon: MailEdit24Regular,
  },
  {
    label: "Suggest Folder",
    prompt: "Based on this email, which folder should it be filed in and why?",
    Icon: Folder24Regular,
  },
  {
    label: "Suggest Tags",
    prompt: "What categories or tags would be appropriate for this email?",
    Icon: Tag24Regular,
  },
] as const;

const useStyles = makeStyles({
  grid: {
    display: "grid",
    gridTemplateColumns: "1fr 1fr",
    ...shorthands.gap("6px"),
  },
  card: {
    display: "flex",
    flexDirection: "column",
    alignItems: "flex-start",
    justifyContent: "center",
    rowGap: "4px",
    minHeight: "52px",
    ...shorthands.padding("8px", "10px"),
    ...shorthands.borderRadius(tokens.borderRadiusLarge),
    ...shorthands.border("1px", "solid", tokens.colorNeutralStroke2),
    backgroundColor: tokens.colorNeutralBackground1,
    cursor: "pointer",
    transitionProperty: "box-shadow, transform, border-color",
    transitionDuration: tokens.durationNormal,
    ":hover": {
      transform: "translateY(-1px)",
      boxShadow: tokens.shadow8,
      ...shorthands.borderColor(tokens.colorBrandStroke1),
    },
    ":disabled": {
      cursor: "not-allowed",
      transform: "none",
      boxShadow: "none",
      opacity: 0.5,
    },
  },
  icon: {
    color: tokens.colorBrandForeground1,
    fontSize: "20px",
  },
  label: {
    fontSize: tokens.fontSizeBase200,
    fontWeight: tokens.fontWeightSemibold,
    color: tokens.colorNeutralForeground1,
  },
});

export function QuickActions({ emailContext, onAction, disabled }: QuickActionsProps) {
  const styles = useStyles();
  const hasContext = emailContext !== null;
  const isDisabled = disabled || !hasContext;

  return (
    <div className={styles.grid}>
      {ACTIONS.map(({ label, prompt, Icon }) => (
        <Tooltip
          key={label}
          content={hasContext ? label : "Open an email first"}
          relationship="label"
        >
          <button
            type="button"
            className={styles.card}
            disabled={isDisabled}
            onClick={() => onAction(prompt)}
          >
            <Icon className={styles.icon} aria-hidden />
            <span className={styles.label}>{label}</span>
          </button>
        </Tooltip>
      ))}
    </div>
  );
}
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `npm run test -- tests/components/QuickActions.test.tsx`
Expected: PASS — accessible names come from the Tooltip label (`relationship="label"`), matching the pre-existing queries.

- [ ] **Step 5: Commit**

```bash
git add src/taskpane/components/QuickActions.tsx tests/components/QuickActions.test.tsx
git commit -m "refactor(chat): richer QuickActions card grid with icons and hover

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

### Task 8: Full-suite verification

**Files:** none (verification only).

- [ ] **Step 1: Type-check**

Run: `npx tsc --noEmit`
Expected: no errors.

- [ ] **Step 2: Lint**

Run: `npm run lint`
Expected: zero warnings.

- [ ] **Step 3: Full test suite**

Run: `npm run test`
Expected: all tests pass.

- [ ] **Step 4: Coverage on boundary modules**

Run: `npm run test:coverage`
Expected: `office-auth.ts` and `mailbox-adapter.ts` ≥ 80% branch coverage.

---

## Self-Review

**Spec coverage:**
- §1 Graph reconnect — office-auth prompt/account (Task 1), adapter intent/account (Task 2), badge menu (Task 3), Settings section (Task 4). ✓
- §2 Style preferences — editor component (Task 5), SettingsPanel integration + persistence + budget error (Task 6). ✓ Inline chat dropdowns intentionally untouched (override remains). ✓
- §3 QuickActions polish — Task 7. ✓
- Tests strategy + coverage — per-task tests + Task 8. ✓

**Refinements vs. the design doc (intentional, noted for the reviewer):**
- Reconnect exposes a semantic `ReconnectIntent` (`switch_account` / `expand_permissions`) instead of raw `{ prompt, scopes }`, so components never import `FEATURE_SCOPES`/MSAL prompt strings — tighter boundary discipline (B3).
- Settings ships two reconnect buttons (the two intents) + account display rather than three overlapping buttons (YAGNI).
- Save ordering (the open question from the spec): provider settings persist first, then the style profile; each failure surfaces via the existing `error` MessageBar without discarding the other write.

**Placeholder scan:** none — every step carries full code/commands.

**Type consistency:** `ReconnectIntent`, `reconnectGraphAdapter`, `getConnectedAccountName`, `getActiveGraphAccountName`, `StyleProfileEditorProps` are defined once and referenced consistently across tasks; `StyleProfile` fields match `settings.ts`.
