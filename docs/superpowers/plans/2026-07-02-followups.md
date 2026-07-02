# Follow-up plan — remaining items (post PR #1)

> Backlog from the `feat/live-email-context` branch reviews (PR #1).
> Independent, prioritized items. Each is self-contained (TDD, dedicated commit).
> Commit/test conventions unchanged; `npm run test` + `npx tsc --noEmit` + `npm run lint` green before each commit.

Priorities: **P1** = must do before next release · **P2** = useful debt · **P3** = cosmetic/nice-to-have.

---

## P1 — Manifest validation (`npm run validate`) red

**Problem.** `npm run validate` (`office-addin-manifest@2.1.5`, latest version) fails:
`/extensions/0/ribbons/0/tabs/0/groups/0 must NOT have additional properties … builtInGroupId`.
The markup (`manifest.json`, custom group `id/label/icons/controls` under `builtInTabId: "TabDefault"`)
**complies with Microsoft's documentation** (documented unified-manifest pattern). The error is a false
positive of the validator, **pre-existing on `main`**. This is a currently-red CI gate (B4).

**Options (decision required):**
1. **CI workaround** — exclude `validate` from the gate or mark it non-blocking, with a comment + link
   to the tool issue, until an upstream fix in `office-addin-manifest`. *(recommended — doesn't mutate
   valid markup.)*
2. **Open an upstream ticket** on `office-addin-manifest` and track it.
3. **Rewrite the ribbon** to satisfy the validator — **not recommended**: risk of breaking the real add-in.

**Deliverable.** A firm decision + consistent CI (green, or `validate` explicitly non-blocking with
justification). No unit test (out of Vitest scope).

**Files.** `.github/workflows/quality-gate.yml`, `manifest.json` (option 3 only).

---

## P2 — Factor out the adapters' compose/reply logic

**Problem.** `displayNewMessageForm` / `displayReplyForm` are reimplemented in 3 places:
- `openComposeWindow` / `openReplyWindow` (module helpers, `mailbox-adapter.ts:11-23`) — used by `UnavailableMailboxAdapter` (`:406,410`).
- `OfficeJsAdapter` (`mailbox-adapter.ts:250,263`).
- `GraphAdapter` (`mailbox-adapter.ts:369,379`).

Compose/reply always goes through Office.js (ADR-001), so all three adapters should share
a single helper — avoids drift (e.g. fixing the `<br>`/HTML escaping in only one place).

**Fix.** Point `OfficeJsAdapter` and `GraphAdapter` at `openComposeWindow` /
`openReplyWindow` (like `UnavailableMailboxAdapter`). Remove the duplicated bodies.
Verify that HTML escaping is identical and centralized.

**Tests.** Existing `DraftNewEmail_*` / `ReplyToEmail_*` tests for each adapter must
stay green with no changes (unchanged behavior). Add an HTML-escaping test on the shared
helper if needed.

**Files.** `src/taskpane/mailbox-adapter.ts`, `tests/mailbox-adapter.test.ts`. Priority **P2**.

---

## P2 — Graph search: date filters lost when a query is present

**Problem.** Since the `$search`+`$orderby`/`$filter` bug fix (commit `0c8b346`),
`GraphAdapter.searchEmails` switches to a plain KQL `$search` as soon as `options.query` is present —
the `dateFrom`/`dateTo` bounds are then **ignored** (they cannot coexist with `$search` via
`$filter`). Acceptable degradation (avoids a 400) but silent.

**Fix.** Translate the date bounds into the KQL phrase (`received>=YYYY-MM-DD` /
`received<=YYYY-MM-DD`) instead of dropping them, or explicitly document the limitation if the
KQL date syntax proves unreliable across hosts.

**Tests.** `SearchEmails_WithQueryAndDateRange_IncludesReceivedInKql` — assert that the `$search` URL
contains the `received` constraints. `tests/mailbox-adapter.test.ts`. Priority **P2**.

---

## P3 — Clean up the `getCallbackTokenAsync` stub in the test setup

**Problem.** `tests/vitest.setup.ts:44` still stubs `getCallbackTokenAsync`, no longer used anywhere
in `src/` (only mentioned in a comment in `office-auth.ts:3`). Leftover from the
old EWS callback-token path replaced by NAA.

**Fix.** Remove the mock line.

**Tests.** Full suite green after removal (no test should depend on it).
`tests/vitest.setup.ts`. Priority **P3**.

---

## P3 — Decide the lint scope for test files

**Problem.** `eslint.config.mjs` no longer has `tests/**` in `ignores` (the old `eslint.config.js`
did). In practice `npm run lint` targets `src/**/*` by default (`office-addin-lint`), so tests
aren't linted today; but a direct `eslint` run on `tests/` would now apply.

**Fix.** Explicit choice: either re-ignore `tests/**`, or embrace linting the tests and wire
it into `npm run lint` (`--files "{src,tests}/**/*.{ts,tsx}"`) for consistency.

**Tests.** N/A (config). `eslint.config.mjs`, possibly `package.json`. Priority **P3**.

---

## P3 — Warm up MSAL to make the interactive popup more reliable

**Problem.** `getGraphTokenInteractive` (`office-auth.ts:59`) does `await
createNestablePublicClientApplication(...)` before `acquireTokenPopup`. On the first "Connect"
click, if the instance isn't already memoized (clientId different from the silent one at mount),
the async gap after the gesture can cause some browsers to block the popup. Self-healing (retry via
"Connection failed. Please try again."), so low impact.

**Fix.** Ensure `getMsalInstance` is already resolved before opening the popup (the silent call at
mount already warms it up in the nominal case); otherwise, initialize the MSAL instance as
early as possible (e.g. after `detectAdapter`) so the click opens the popup synchronously.

**Tests.** Hard to unit test (browser behavior) — manual validation via sideload.
`src/taskpane/office-auth.ts`. Priority **P3**.

---

## P3 — Clickable "Not connected" badge (nice-to-have)

**Problem.** The auth spec mentioned a clickable "Not connected" badge as a secondary option; dropped
(YAGNI) in favor of the MessageBar banner. Optional.

**Fix.** Make the badge clickable when `adapter.type === "unavailable"` → same
`handleConnect()`.

**Tests.** `ChatPanel_WhenBadgeClickedWhileUnavailable_TriggersConnect`.
`src/taskpane/components/ChatPanel.tsx`, `tests/components/ChatPanel.test.tsx`. Priority **P3**.

---

## Suggested order

1. **P1** manifest (unblocks CI) — decision + implementation.
2. **P2** compose/reply factoring, then Graph KQL dates.
3. **P3** cleanups (test stub, lint scope, MSAL warmup, clickable badge) — groupable in one pass.
