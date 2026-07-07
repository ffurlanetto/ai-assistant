# Axis 1 — Synthetic dashboard / daily overview — Design

> Design spec for Bloc B, Axis 1 (P1 · Effort M) on `feat/live-email-context`.
> A read-only mailbox overview surface with an on-demand AI "summarize my day"
> layer. Next step after this spec: the implementation plan under
> `docs/superpowers/plans/`.

**Goal.** A dashboard panel that summarizes the mailbox at a glance: unread
count, a needs-reply queue, today's meetings, and a category breakdown — plus an
optional, on-demand AI "what needs attention today" summary. Fed by the existing
`mailbox-adapter` (Graph when connected, EWS fallback), aggregated in a new
boundary module, rendered by a presentational component.

**Scope guard (YAGNI).** No auto-refresh/polling, no persistence of dashboard
state, no calendar write, no per-metric configuration UI, no injecting the AI
summary into the chat thread. The AI summary is display-only and on-demand.

---

## Global constraints

- Fluent UI React **v9** only (`@fluentui/react-components` / `@fluentui/react-icons`) — never v8. Wrap test renders in `<FluentProvider>`.
- **No Office.js calls inside components** (CLAUDE.md B3). All mailbox reads go through the existing `MailboxAdapter`; aggregation lives in a new boundary module `src/taskpane/dashboard.ts` (no React, no Office.js). Components receive computed data + callbacks only.
- Batch reads before writes; avoid redundant round-trips (CLAUDE.md B3). The category tally reuses an existing `listEmails` read rather than issuing a separate one.
- The AI summary sends a **compact digest** (counts, subjects/senders, meeting titles/times, top categories) to `ai-client` — never raw mail bodies. It reuses the existing prompt-injection hardening: the digest is framed as untrusted content.
- Never log secrets/PII. Metric-read failures degrade gracefully and are recorded via `debugLog`, never thrown to the user.
- Test naming: `[Subject]_[Scenario]_[ExpectedResult]`. Boundary module targets ≥ 80 % branch coverage.
- Full suite (`npm run test`) + `npx tsc --noEmit` + `npm run lint` green before every commit.

---

## Architecture

Three layers, mirroring the Bloc A history slice:

1. **Adapter enrichment (`mailbox-adapter.ts`)** — add `categories: string[]` to `EmailSummary`. No new interface methods.
2. **New boundary module (`dashboard.ts`)** — pure aggregation over a `MailboxAdapter`; returns computed `DashboardData`. Fully unit-testable with a fake adapter.
3. **Presentational component (`DashboardPanel.tsx`)** — renders `DashboardData` + fires callbacks. No data-fetching logic inside.

**Wiring.** A dashboard icon button in the `ChatPanel` header (next to
History / Rules / Settings) sets a `showDashboard` boolean → panel-swaps to
`DashboardPanel`, the same pattern as `showHistory`. Chat remains the default
surface (unchanged first paint).

---

## Slice 1 — Adapter: enrich `EmailSummary` with categories + a `recent` filter

`EmailSummary` gains a `categories` field so the dashboard can tally without a
new adapter method:

```typescript
export interface EmailSummary {
  id: string;
  subject: string;
  from: string;
  receivedAt: string;
  isRead: boolean;
  preview: string;
  categories: string[]; // Outlook categories on the message; [] when none
}
```

- **Graph** (`GraphAdapter.toSummary`): add `categories` to the `$select`/fields and map `msg.categories ?? []`.
- **EWS** (`parseEwsItems`): parse categories best-effort from the EWS item; default to `[]` when absent (on-premises EWS may not surface them).
- Existing `toSummary` / `parseEwsItems` tests are extended to assert the field maps through (Graph) and defaults to `[]` (EWS).

The category breakdown scans a **recent inbox slice** (the user's chosen scope),
not today-only. `ListFilter` has no such value today (`today | unread |
needs_reply`), so add one:

```typescript
export type ListFilter = "today" | "unread" | "needs_reply" | "recent";
```

- **Graph**: `"recent"` uses no `$filter`, orders `receivedDateTime desc`, `$top=50` (same shape the method already builds, minus the filter clause).
- **EWS**: `"recent"` uses an empty restriction (`findItemXml("")`), which already returns the most recent items ordered by received date.
- The `CATEGORY_SCAN_CAP` (~50) aligns with the adapter's existing top-50 page, so the tally is a single paged read — no extra round-trip.
- Add adapter tests for the `"recent"` branch on both Graph and EWS.

---

## Slice 2 — `dashboard.ts` boundary module

### Data model

```typescript
// src/taskpane/dashboard.ts
import type { MailboxAdapter, EmailSummary, CalendarEvent } from "./mailbox-adapter";

export interface CategoryCount {
  name: string;   // category display name; "Uncategorized" bucket for messages with none
  count: number;
}

export interface DashboardData {
  unreadCount: number;
  needsReply: EmailSummary[];    // capped to NEEDS_REPLY_CAP
  meetings: CalendarEvent[];     // today's events; [] when unavailable
  categories: CategoryCount[];   // tally over recent inbox slice, desc by count
  meetingsUnavailable: boolean;  // true when calendar needs Graph (EWS fallback)
}

export async function loadDashboard(adapter: MailboxAdapter): Promise<DashboardData>;
```

Named constants (module-level): `NEEDS_REPLY_CAP` (~10), `CATEGORY_SCAN_CAP` (~50).

### Behavior of `loadDashboard`

- Issues reads with **`Promise.allSettled`** so one failing metric never blanks the whole dashboard — each metric degrades to its empty value independently; rejections are `debugLog`'d, never thrown.
- `unreadCount` ← `listEmails("unread")`.length.
- `needsReply` ← `listEmails("needs_reply")`, sliced to `NEEDS_REPLY_CAP`.
- `meetings` ← `listCalendarEvents(todayStartIso, todayEndIso)`. On the calendar-requires-Graph rejection (EWS fallback), set `meetingsUnavailable: true`, `meetings: []`.
- `categories` ← tally over the recent inbox slice returned by `listEmails("recent")` (capped at `CATEGORY_SCAN_CAP`): count each `.categories[]` entry; messages with none fall into an `"Uncategorized"` bucket; result sorted desc by count. `"recent"` is the filter added in Slice 1 — a single top-50 paged read.

### Tests (Slice 2) — ≥ 80 % branches

- `loadDashboard_AllReadsSucceed_ReturnsAggregatedData`
- `loadDashboard_UnreadReadFails_DegradesToZeroAndOtherMetricsSurvive`
- `loadDashboard_CalendarNeedsGraph_SetsMeetingsUnavailable`
- `loadDashboard_NeedsReplyExceedsCap_TruncatesToCap`
- `loadDashboard_MessagesWithNoCategories_BucketsAsUncategorized`
- `loadDashboard_MixedCategories_SortsByCountDesc`

---

## Slice 3 — `DashboardPanel.tsx` (presentational)

Props: `data: DashboardData`, `loading: boolean`, `summary: string | null`,
`summaryState: "idle" | "loading" | "error"`, `onSummarize()`, `onClose()`.

- Renders stat tile (unread count), needs-reply list (subject + sender), today's meetings (title + time), category breakdown (name + count bars/rows).
- `meetingsUnavailable` → renders the EWS hint ("Calendar requires Graph (Exchange Online)."), not an empty meetings block.
- **"Summarize my day"** button fires `onSummarize`; `summaryState==="loading"` shows `<Spinner>`; `"error"` shows a Fluent `MessageBar`; a rendered `summary` shows in a Fluent surface.
- Empty states: zero unread, empty needs-reply, no categories each render a friendly message.
- No storage/fetch logic inside the component.

### Tests (Slice 3) — RTL, wrapped in `<FluentProvider>`

- Renders tiles/lists from props; category rows in given order.
- `meetingsUnavailable` renders the hint rather than an empty block.
- "Summarize my day" fires `onSummarize`; loading → `<Spinner>`; error → `MessageBar`.
- Empty-state messages for zero unread / empty needs-reply / no categories.

---

## Slice 4 — ChatPanel wiring + AI summary

- New state: `showDashboard: boolean`, `dashboardData: DashboardData | null`, `dashboardSummary: string | null`, `dashboardSummaryState`.
- Header dashboard icon → `loadDashboard(adapter)` then `setShowDashboard(true)`; panel-swap renders `DashboardPanel`, mirroring the `showHistory` block.
- **`onSummarize`**: build a compact text digest from the already-loaded `DashboardData` (counts, needs-reply subjects/senders, meeting titles/times, top categories) and send **that digest** to `ai-client` — not raw bodies. Frame as untrusted content (existing hardening).
- States: idle → loading (`<Spinner>`) → rendered summary → error (`MessageBar`, detail to `debugLog`). If no API key is configured and the endpoint isn't loopback, route to Settings — same guard as `handleSend`.
- The summary is **display-only in the dashboard** — not persisted, not added to conversation history.

### Tests (Slice 4)

- Dashboard icon opens the panel and invokes `loadDashboard`.
- `onSummarize` calls `ai-client` with the digest and renders the returned text; error path renders the `MessageBar`.
- Missing API key (non-loopback) routes to Settings.

---

## Build order

1. Slice 1 — adapter `categories` enrichment (smallest; unblocks the tally).
2. Slice 2 — `dashboard.ts` + tests.
3. Slice 3 — `DashboardPanel` + tests.
4. Slice 4 — ChatPanel wiring + AI summary.

Each slice is an independent commit (or small series) following TDD.

---

## Out of scope / deferred

Auto-refresh/polling, dashboard-state persistence, calendar write, per-metric
config, top-senders metric, injecting the AI summary into chat history,
dashboard-as-landing-surface. Revisit per business need; other Bloc B axes get
their own spec → plan → implementation cycle.
