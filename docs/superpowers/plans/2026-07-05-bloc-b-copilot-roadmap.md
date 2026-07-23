# Bloc B — "Co-pilot" roadmap (14 axes)

> Roadmap for evolving the add-in from a triage tool into a productivity
> assistant. **This is not an implementation plan.** Each axis is an independent
> sub-project that gets its own brainstorming → spec → plan → implementation
> cycle when it is picked up. This document captures scope, a first-cut approach,
> dependencies, and priority so we can sequence the work.
>
> Prereq for all axes: Bloc A shipped (history, settings tabs, refresh-models fix).
> See `docs/superpowers/specs/2026-07-05-bloc-a-history-settings-design.md`.
>
> **2026-07-18 update.** Axes 1–3 have shipped (see status notes inline). Axes 8–14
> and the technical-debt list at the end were added after a full feature-inventory
> pass over the current codebase, to capture gaps the original 7 axes didn't cover.

Legend — Priority: **P1** next up · **P2** valuable · **P3** later.
Effort: **S** (≈1–2 commits) · **M** (a few slices) · **L** (multi-slice sub-project).

---

## Axis 1 — Synthetic dashboard / daily overview
**Priority P1 · Effort M.** Highest daily value, mostly read-only, low risk.
**Status: shipped** — `dashboard.ts` + `DashboardPanel.tsx`.

- **What.** A dashboard surface summarizing the mailbox at a glance: unread count, flagged/awaiting-reply, today's meetings, top senders, category breakdown.
- **Approach.** New tab/panel fed by `mailbox-adapter` (Graph when connected, EWS fallback). Aggregation logic in a boundary module (`dashboard.ts`), presentational component consumes computed data. Optional AI layer: a short "what needs attention today" summary via `ai-client`.
- **Depends on.** Graph read scope (already `Mailbox.ReadWrite.User`). Batch reads through the adapter (CLAUDE.md B3 — no redundant round-trips).
- **Open questions.** Which metrics matter most? Calendar included (needs calendar read grounding — see Bloc-A-era `gap-1-grounding-calendar-attachments` plan)?

## Axis 2 — Action tracking (tasks / reminders / snooze)
**Priority P1 · Effort L.** High value; introduces persistent per-item state.
**Status: partially shipped** — `tasks.ts` + `TasksPanel.tsx` exist, but as a
**local-only store** (`localStorage`, device-bound). The native-surface part
(Graph To Do/Planner sync) and snooze are still open — see Axis 8 below, which
picks up exactly this remainder rather than duplicating it as a new axis.

- **What.** Turn an email into a tracked action: create a follow-up task, set a reminder, snooze an email out of view until a date.
- **Approach.** Prefer **native surfaces** where possible: Microsoft To Do / Planner via Graph for tasks; Outlook flags/categories for lightweight tracking; snooze via `deferredDeliveryTime`/move-to-folder + scheduled resurfacing. A boundary module `actions.ts` wraps the chosen mechanism. Local reminders that survive across sessions need storage (reuse the `history.ts` localStorage pattern, or Graph tasks as source of truth).
- **Depends on.** Possibly new Graph scopes (`Tasks.ReadWrite`) → manifest change + consent flow (reuse the NAA/consent machinery already in `mailbox-adapter`).
- **Open questions.** Native (To Do/Planner) vs in-add-in store? Snooze semantics (move vs hide)?

## Axis 3 — Semantic intelligence (urgency detection, AI suggestions)
**Priority P2 · Effort M.** Builds naturally on the existing agent loop.
**Status: shipped** — `insights.ts` + `EmailInsightBanner.tsx`/`use-email-insight.ts`.
One loose end: the `"schedule"` suggested action has no corresponding write
capability — see Axis 9 (calendar write actions).

- **What.** Detect urgency/importance, surface suggested next actions ("reply", "delegate", "schedule"), highlight deadlines/asks in the body.
- **Approach.** Extend `ai-client`/`agent-loop` with a classification prompt returning structured JSON (urgency, category, suggested actions), rendered as chips/badges. Reuse the existing prompt-injection hardening (commit `cda7c5b`) — treat email content as untrusted. Feeds Axis 1 (dashboard "needs attention") and Axis 2 (suggested tasks).
- **Depends on.** Robust JSON handling (existing CategoriesTab pattern: surface a clear error on invalid JSON, never crash — B6).
- **Open questions.** On-demand vs automatic-on-open (cost/latency)? Confidence display?

## Axis 4 — Advanced attachment handling (extraction, bulk save)
**Priority P2 · Effort M.**

- **What.** List attachments across a selection, extract text/content for AI grounding, bulk-save to OneDrive/SharePoint or download.
- **Approach.** Attachment access via Graph (`/messages/{id}/attachments`) through the adapter. Extraction for AI grounding ties into the `gap-1-grounding-calendar-attachments` work. Bulk-save writes to OneDrive via Graph (`Files.ReadWrite`).
- **Depends on.** New Graph scopes (`Files.ReadWrite`) → manifest + consent. Size/type guards; never auto-open untrusted content.
- **Open questions.** Which destinations (OneDrive only for v1)? Inline vs on-request extraction?

## Axis 5 — Collaboration integrations (Teams / Planner)
**Priority P3 · Effort L.** Broadest surface, most external dependencies.

- **What.** Push an email/thread into a Teams channel or chat; create a Planner task from an email; share a summary.
- **Approach.** Graph endpoints for Teams messages and Planner tasks, behind `collab.ts`. Strongly overlaps Axis 2 (Planner tasks). Likely staged: Planner first (reuses Axis 2), Teams messaging second.
- **Depends on.** Significant new scopes (`ChannelMessage.Send`, `Group.ReadWrite`, `Tasks.ReadWrite`) → manifest + admin-consent considerations (governance, see `gap-5-governance-policy-config`).
- **Open questions.** Admin-consent tenant requirements? Scope creep vs least-privilege (A5).

## Axis 6 — Proactive security (phishing detection, sensitive-data redaction)
**Priority P2 · Effort M.** Defensive; aligns with the project's security posture.

- **What.** Flag likely phishing (spoofed sender, suspicious links, urgency cues); redact sensitive data (PII, secrets) before content is sent to the AI endpoint.
- **Approach.** Redaction is a **pre-send filter** in `ai-client`/`agent-loop` (client-side, deterministic patterns + optional AI pass) — reduces data egress, complements existing prompt-injection hardening. Phishing signals combine header/link heuristics with an AI classification (Axis 3 shares the pipeline).
- **Depends on.** Existing egress-consent posture (the v1.7 audit BLOCKER B1 area) — redaction directly serves that. No new scopes for redaction; link/header analysis uses already-read message data.
- **Open questions.** Redaction default-on vs opt-in? False-positive tolerance on phishing flags?

## Axis 7 — Backup / archiving for long-term compliance
**Priority P3 · Effort M.**

- **What.** Export/archive conversations, decisions, and AI outputs for retention/compliance; align with retention labels (already partially handled — commit `7fb416b`).
- **Approach.** Export history + AI interactions to a durable store (OneDrive/SharePoint via Graph, or download). Respect and surface Microsoft Purview retention labels. Tie to governance policy config (`gap-5-governance-policy-config`).
- **Depends on.** `Files.ReadWrite` (shared with Axis 4); retention-label read/apply already scaffolded.
- **Open questions.** What must be retained (transcripts, decisions, both)? Format (JSON, PDF, EML)? Tenant retention integration depth?

## Axis 8 — Native task sync + snooze (completing Axis 2)
**Priority P1 · Effort M.** Closes the biggest gap left by Axis 2's local-only store.

- **What.** Sync `tasks.ts` follow-ups to Microsoft To Do via Graph so they survive a device change and get native reminders/notifications; add snooze (hide an email until a date, then resurface it).
- **Approach.** Extend the existing `FollowUpTask` model with a Graph To Do task id; write-through on create/toggle/delete. Snooze via move-to-folder + a scheduled resurfacing check (no server, so this has to be client-driven — e.g. checked on `Office.onReady`/`ItemChanged`, not a true background job).
- **Depends on.** `Tasks.ReadWrite` Graph scope → manifest change + consent flow (reuse existing NAA machinery). EWS-only accounts degrade to local-only, same pattern as every other Graph-only feature in this app.
- **Open questions.** Two-way sync (edits in To Do reflected back) or one-way (add-in → To Do only)? Snooze semantics identical to what Axis 2 already flagged.

## Axis 9 — Calendar write actions (schedule / respond to meetings)
**Priority P2 · Effort M.** Closes the loop Axis 3 already opened.

- **What.** Let the agent create a calendar event, or accept/decline/propose-new-time on a meeting request — today `list_calendar_events` is read-only, so the `"schedule"` suggested action in `insights.ts` has nothing to call.
- **Approach.** New `MailboxAdapter` methods (`createEvent`, `respondToEvent`) via Graph `/me/events`; new agent tools (`create_calendar_event`, `respond_to_meeting`) following the same confirm-before-write pattern as `move_email`/`delete_email` where the action isn't trivially reversible.
- **Depends on.** Graph calendar write scope (`Calendars.ReadWrite`, currently only read is implied) → manifest + consent. EWS has no equivalent — Graph-only, same degrade-with-message pattern as folders/labels.
- **Open questions.** Confirmation required for every write, or only for accepting on the user's behalf? Timezone handling across the user's and organizer's zones.

## Axis 10 — Action history / undo
**Priority P2 · Effort S–M.** Cheap safety net given how much write surface already exists.

- **What.** A visible log of the agent's recent write actions (move, tag, delete, apply rule) with a one-click "undo the last action" — moving an email back, removing a just-applied tag, etc.
- **Approach.** A thin `action-history.ts` boundary module recording `{type, itemId, before, after, timestamp}` for each write already going through `mailbox-adapter`; inverse operations reuse the adapter methods that already exist (`moveEmail` back to the original folder, `removeLabel` for a just-applied tag). Deletions are already recoverable via "Deleted Items" (per the existing confirmation copy) so undo for those is lower priority than move/tag.
- **Depends on.** Nothing new scope-wise — purely client-side bookkeeping around calls that already happen.
- **Open questions.** How far back does undo reach (last action only, or a short stack)? Does it survive a task-pane reload?

## Axis 11 — AI usage transparency (cost / token visibility)
**Priority P3 · Effort S.** Small, but relevant given the app calls a user-supplied, potentially metered endpoint.

- **What.** Surface approximate token usage and/or estimated cost per conversation or per day, since `ai-client.ts` talks to whatever OpenAI-compatible endpoint the user configured (including paid ones) with no visibility into consumption.
- **Approach.** Most `/chat/completions` responses already include a `usage` block — capture and accumulate it (session-local, or persisted like `history.ts`) and surface a small counter in the UI. No cost table for arbitrary third-party endpoints — token counts only unless the user's configured provider/model is a known one.
- **Depends on.** Nothing new — read-only use of data already in the response.
- **Open questions.** Per-conversation vs cumulative? Worth a cost estimate at all, given the model/provider is user-configurable and pricing isn't knowable in general?

## Axis 12 — Theming (dark mode / high contrast)
**Priority P3 · Effort S.** Currently light-mode only by explicit design (`theme.ts`), unlike the dark/high-contrast guidance in CLAUDE.md B3.

- **What.** Dark and high-contrast `Theme` variants alongside `bnpLightTheme`, switched either from the OS preference or a manual toggle in Settings.
- **Approach.** `createDarkTheme(bnpBrand)`/high-contrast equivalent from `@fluentui/react-components`, `FluentProvider` theme picked at `App.tsx`'s root based on `window.matchMedia('(prefers-color-scheme: dark)')` with a manual override persisted in `roamingSettings`.
- **Depends on.** Nothing new — Fluent UI v9 (already the UI library) ships this out of the box.
- **Open questions.** OS-driven only, or also a manual toggle? Contrast-check the BNP brand ramp against WCAG AA before shipping.

## Axis 13 — Localization / i18n
**Priority P3 · Effort L.** No i18n infrastructure exists today — `translate-to-english` (2026-07-02) went the *other* direction (consolidating everything to English), so this would be a genuinely new capability, not a revert.

- **What.** Multi-language UI (starting with French, given the BNP Paribas branding), with the AI's own reply language already partly covered by the style profile's `language` field but the *chrome* (buttons, labels, settings) still hardcoded English.
- **Approach.** Introduce `react-intl` or `i18next`, extract current hardcoded strings into a message catalog, locale picked from `Office.context.displayLanguage` with a manual override in Settings.
- **Depends on.** Nothing scope-wise — pure frontend change, but touches nearly every component (large diff, hence Effort L).
- **Open questions.** Which languages beyond French/English? Translate AI-generated content too, or only the UI chrome?

## Axis 14 — Automatic / background triage
**Priority P3 · Effort M.** `triage.ts`'s `autoApply` flag exists but nothing currently triggers a triage pass automatically.

- **What.** Run the user's triage rules automatically as new mail arrives, rather than only when explicitly requested from chat.
- **Approach.** Hook `ItemChanged`/a periodic check while the task pane is open to run the existing `classifyBatch`-style flow with `autoApply: true` against new messages only (track a high-water mark to avoid reprocessing). A task pane add-in has no true background execution — this only runs while Outlook (and ideally the task pane) is open, which must be communicated clearly so it doesn't read as a promise of guaranteed always-on triage.
- **Depends on.** Nothing new scope-wise — reuses `triage.ts` end-to-end. The confirmation-vs-autoApply UX (G6 blast-radius guardrail) needs revisiting for a fully unattended path.
- **Open questions.** Silent auto-apply vs a digest notification of what was auto-triaged? Rate limiting to avoid hammering the AI endpoint on a burst of new mail?

---

## Technical debt / polish (not axes, but worth tracking here)

- **Missing dedicated tests** for `FolderSuggestButton`/`TagSuggestButton` — only covered indirectly via `ChatPanel.test.tsx` integration, unlike `Citations`/`EmailList` which each have their own test file.
- **Bundle size** — `taskpane.js` is ~1 MiB, well past the 500 KB budget CLAUDE.md A10 accepts as a signed-off exception; the markdown/HAST toolchain (`react-markdown`+`remark-gfm`+`rehype-sanitize`) is the likely driver. Code-splitting/lazy-loading candidate.
- **CLAUDE.md B5 architecture section is stale** — still describes a tab-based UI (`SummarizeTab`/`DraftTab`/`SortTab`/`CategoriesTab`) that no longer exists; the app is a unified `ChatPanel` today. Worth a docs-only pass so the project's own memory file doesn't mislead future work.
- **No accessibility (a11y) test coverage** — CLAUDE.md's test/security checklists don't mention keyboard navigation or screen-reader auditing, despite this being an enterprise Office add-in.
- **Occasional CI-only test flakiness** on settings/consent-flow tests, partially mitigated (timeouts raised) but not root-caused.

---

## Suggested sequencing

1. ~~**Axis 1 (dashboard)**~~ — shipped.
2. ~~**Axis 3 (semantic intelligence)**~~ — shipped.
3. **Axis 8 (native task sync + snooze)** — P1, finishes what Axis 2 already started rather than opening new surface.
4. **Axis 10 (action history / undo)** — P2 but cheap (Effort S–M), high safety value given how much write surface already ships.
5. **Axis 6 (proactive security)** — P2; redaction hardens data egress early.
6. **Axis 9 (calendar write actions)** — P2; closes the "schedule" loop Axis 3 already opened.
7. **Axis 4 (attachments)** — P2; unlocks richer grounding.
8. **Axis 12 (theming)** and **Axis 11 (usage transparency)** — P3 but Effort S, easy wins whenever there's a slice free.
9. **Axis 7 (archiving)**, **Axis 5 (Teams/Planner)**, **Axis 13 (i18n)**, **Axis 14 (background triage)** — P3, broadest scope/consent footprint or largest diffs, last.

Sequencing is a proposal, not a commitment — reprioritize per business need when
each axis is picked up. Each axis starts with its own brainstorming pass.
