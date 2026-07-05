# Bloc B — "Co-pilot" roadmap (7 axes)

> Roadmap for evolving the add-in from a triage tool into a productivity
> assistant. **This is not an implementation plan.** Each axis is an independent
> sub-project that gets its own brainstorming → spec → plan → implementation
> cycle when it is picked up. This document captures scope, a first-cut approach,
> dependencies, and priority so we can sequence the work.
>
> Prereq for all axes: Bloc A shipped (history, settings tabs, refresh-models fix).
> See `docs/superpowers/specs/2026-07-05-bloc-a-history-settings-design.md`.

Legend — Priority: **P1** next up · **P2** valuable · **P3** later.
Effort: **S** (≈1–2 commits) · **M** (a few slices) · **L** (multi-slice sub-project).

---

## Axis 1 — Synthetic dashboard / daily overview
**Priority P1 · Effort M.** Highest daily value, mostly read-only, low risk.

- **What.** A dashboard surface summarizing the mailbox at a glance: unread count, flagged/awaiting-reply, today's meetings, top senders, category breakdown.
- **Approach.** New tab/panel fed by `mailbox-adapter` (Graph when connected, EWS fallback). Aggregation logic in a boundary module (`dashboard.ts`), presentational component consumes computed data. Optional AI layer: a short "what needs attention today" summary via `ai-client`.
- **Depends on.** Graph read scope (already `Mailbox.ReadWrite.User`). Batch reads through the adapter (CLAUDE.md B3 — no redundant round-trips).
- **Open questions.** Which metrics matter most? Calendar included (needs calendar read grounding — see Bloc-A-era `gap-1-grounding-calendar-attachments` plan)?

## Axis 2 — Action tracking (tasks / reminders / snooze)
**Priority P1 · Effort L.** High value; introduces persistent per-item state.

- **What.** Turn an email into a tracked action: create a follow-up task, set a reminder, snooze an email out of view until a date.
- **Approach.** Prefer **native surfaces** where possible: Microsoft To Do / Planner via Graph for tasks; Outlook flags/categories for lightweight tracking; snooze via `deferredDeliveryTime`/move-to-folder + scheduled resurfacing. A boundary module `actions.ts` wraps the chosen mechanism. Local reminders that survive across sessions need storage (reuse the `history.ts` localStorage pattern, or Graph tasks as source of truth).
- **Depends on.** Possibly new Graph scopes (`Tasks.ReadWrite`) → manifest change + consent flow (reuse the NAA/consent machinery already in `mailbox-adapter`).
- **Open questions.** Native (To Do/Planner) vs in-add-in store? Snooze semantics (move vs hide)?

## Axis 3 — Semantic intelligence (urgency detection, AI suggestions)
**Priority P2 · Effort M.** Builds naturally on the existing agent loop.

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

---

## Suggested sequencing

1. **Axis 1 (dashboard)** — P1, read-only, immediate visibility, no new scopes.
2. **Axis 3 (semantic intelligence)** — P2 but low-cost; feeds Axis 1 and Axis 2.
3. **Axis 2 (action tracking)** — P1 value, but heavier (scopes + persistence); benefits from Axis 3's suggestions.
4. **Axis 6 (proactive security)** — P2; redaction hardens data egress early.
5. **Axis 4 (attachments)** — P2; unlocks richer grounding.
6. **Axis 7 (archiving)** and **Axis 5 (Teams/Planner)** — P3; broadest scope/consent footprint, last.

Sequencing is a proposal, not a commitment — reprioritize per business need when
each axis is picked up. Each axis starts with its own brainstorming pass.
