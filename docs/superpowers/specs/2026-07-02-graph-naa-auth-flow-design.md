# Design — Graph/NAA auth flow rework

**Date**: 2026-07-02
**Status**: approved (design)

## Problem

The pre-PR review of the Graph/NAA workstream (commit `3d9a17b`) surfaced four
nested defects in the authentication flow:

- **#1** — `detectAdapter` computes `settings.graphClientId || GRAPH_CLIENT_ID`.
  Since `config.ts` ships a non-empty GUID, the expression is always true:
  the "no client ID → EWS" branch is unreachable in the shipped build. An
  **on-premises** Exchange user (without Entra/NAA) then falls into
  `UnavailableMailboxAdapter` and loses the mailbox search that EWS offered —
  exactly the regression ADR-001 says to avoid.
- **#3** — `getGraphToken` chains `acquireTokenSilent` then, on failure,
  `acquireTokenPopup`. Since `detectAdapter` is called on `ChatPanel` mount
  (outside a user gesture), the popup gets blocked by the browser;
  the user sees "Not connected" without understanding why.
- **#2** — The unavailability message says "Open Settings and sign in", but
  `SettingsPanel` has no sign-in button — a dead end.
- **#6** — Any silent error (including network/transient) triggers the
  interactive popup.

ADR-001 sets the framework: the EWS callback-token is **deprecated on Exchange
Online** (Graph mandatory there) but remains the only path for **Exchange
on-premises**, where NAA isn't available.

## Decision

Selection model **gated on NAA support**. On mount: **silent-only**
attempt, never a popup. Interactive authentication (popup) only happens from a
**user gesture** — an inline "Connect account" button in the chat.

## Architecture

Layer separation preserved: all Office.js / MSAL calls stay in
`office-auth.ts` and `mailbox-adapter.ts`; components only call boundary
functions.

### `office-auth.ts`

Split `getGraphToken` and add NAA detection:

- `getGraphTokenSilent(clientId: string): Promise<string | null>`
  `acquireTokenSilent` **only**. Returns `null` on any failure (no
  popup). Also `null` if `clientId` is empty.
- `getGraphTokenInteractive(clientId: string): Promise<string | null>`
  `acquireTokenPopup`, meant to be called from a user gesture.
  Returns `null` on blocked/canceled popup / refused consent. `null` if
  `clientId` is empty.
- `isNaaSupported(): boolean`
  Wraps `Office.context.requirements.isSetSupported("NestedAppAuth", "1.1")`.

`__resetMsalForTests` kept. No auth error logged in the clear (already
fixed in commit `bb01253`: `debugLog` with error name only).

### `mailbox-adapter.ts`

`detectAdapter` (mount, never a popup):

```
clientId = settings.graphClientId || GRAPH_CLIENT_ID
if (!clientId || !isNaaSupported())  → new OfficeJsAdapter()          // on-prem / EWS  (#1)
token = await getGraphTokenSilent(clientId)
if (token)                           → new GraphAdapter(`Bearer ${token}`)  // ExO connected
else                                 → new UnavailableMailboxAdapter()      // disconnected (#3/#6)
```

New function for the button (user gesture):

```
connectGraphAdapter(settings: AddinSettings): Promise<MailboxAdapter>
  clientId = settings.graphClientId || GRAPH_CLIENT_ID
  token = await getGraphTokenInteractive(clientId)
  if (token) → new GraphAdapter(`Bearer ${token}`)
  else       → new UnavailableMailboxAdapter()
```

`CONNECT_ACCOUNT_MESSAGE` reworded: "Connect your account to search your
mailbox." (the inline button handles the action; no more pointing to Settings/client
ID).

### `ChatPanel.tsx`

- New local state: `connecting: boolean`, `connectError: string | null`.
- When `adapter.type === "unavailable"`: show a `MessageBar`
  (intent `warning`) containing a **"Connect account"** button. While
  connecting, show a `<Spinner>`. The "Not connected" badge triggers the
  same handler.
- `handleConnect()`: `connecting = true` → `connectGraphAdapter(loadSettings())`
  → `setAdapter(result)`. If the result is still `unavailable`,
  `connectError = "Connection failed. Please try again."`. `finally`: `connecting = false`.
- No direct Office.js call: everything goes through `connectGraphAdapter` /
  `detectAdapter`.

## Flow

1. Mount → `detectAdapter(loadSettings())`.
2. NAA unsupported (or no clientId) → `OfficeJsAdapter` (EWS, on-prem).
3. NAA supported + silent token → `GraphAdapter` (ExO connected).
4. NAA supported without token → `UnavailableMailboxAdapter` → `ChatPanel`
   shows the "Connect account" MessageBar.
5. Click "Connect" → `connectGraphAdapter` → `getGraphTokenInteractive`
   (popup, user gesture) → success: `GraphAdapter`; failure: stays
   `Unavailable` + error message.

## Error handling

`getGraphTokenInteractive` returns `null` on blocked/canceled popup/refusal →
`connectGraphAdapter` returns `UnavailableMailboxAdapter` → `ChatPanel` shows
`connectError` in the MessageBar. Never an unhandled exception. Auth errors
are not logged in the clear.

## Tests

- `tests/vitest.setup.ts`: add `Office.context.requirements.isSetSupported`
  to the global mock.
- `tests/office-auth.test.ts`:
  - `GetGraphTokenSilent_WhenAcquireSucceeds_ReturnsToken`
  - `GetGraphTokenSilent_WhenAcquireFails_ReturnsNullWithoutPopup` (assert
    `acquireTokenPopup` never called)
  - `GetGraphTokenSilent_WhenNoClientId_ReturnsNull`
  - `GetGraphTokenInteractive_WhenPopupSucceeds_ReturnsToken`
  - `GetGraphTokenInteractive_WhenPopupFails_ReturnsNull`
  - `IsNaaSupported_DelegatesToIsSetSupported`
- `tests/mailbox-adapter.test.ts`:
  - `DetectAdapter_WhenNaaUnsupported_ReturnsOfficeJsAdapter`
  - `DetectAdapter_WhenNaaSupportedAndSilentToken_ReturnsGraphAdapter`
  - `DetectAdapter_WhenNaaSupportedAndNoToken_ReturnsUnavailableAdapter`
  - `DetectAdapter_WhenNoClientId_ReturnsOfficeJsAdapter`
  - `DetectAdapter_WithRealGraphClientIdAndNaaUnsupported_ReturnsOfficeJsAdapter`
    (config **not mocked** — protects EWS reachability, closes #8)
  - `ConnectGraphAdapter_WhenInteractiveToken_ReturnsGraphAdapter`
  - `ConnectGraphAdapter_WhenInteractiveFails_ReturnsUnavailableAdapter`
- `tests/components/ChatPanel.test.tsx`:
  - `ChatPanel_WhenAdapterUnavailable_ShowsConnectButton`
  - `ChatPanel_WhenConnectSucceeds_ShowsFullAccessBadge`
  - `ChatPanel_WhenConnectFails_ShowsError`

## Out of scope (YAGNI)

- Sign-out button.
- "Connect" button in `SettingsPanel`.
- Fine-grained distinction between network vs auth errors beyond `null`.
- Manifest: the validator's `builtInGroupId` false positive is a pre-existing
  tooling issue, handled separately.
