# ADR-005: Gate AI egress on Microsoft sensitivity labels, with a content-heuristic fallback

**Date:** 2026-07-07
**Status:** Accepted
**Deciders:** ffurlanetto
**Component(s):** new `src/taskpane/data-classification.ts`, `mailbox-adapter.ts` (`GraphAdapter.getSensitivityLabel`), `office-mail.ts` (`EmailContext.id`), `settings.ts`, `policy.ts`, `insights.ts`, `use-email-insight.ts`, `triage.ts`, `agent-loop.ts`, `SettingsPanel.tsx`, `ChatPanel.tsx`, `EmailInsightBanner.tsx`

---

## Context

The organization requires that no secret/sensitive email content ever reach the configured AI endpoint. Today it does not: `ai-client.ts` is a pure transport layer with zero inspection of outgoing content, and four independent code paths build prompts from raw email data — `agent-loop.ts` (full body of the current email, plus any email/attachment pulled in mid-conversation via `get_email_body`/`read_attachment`/`list_emails`/`search_emails`), `insights.ts` (full subject/from/body), `triage.ts` (subject/from + a 200-char preview), and `ChatPanel.tsx`'s day-summary digest (subjects of the "needs reply" list, found while implementing this ADR — same risk profile as the others, folded into the same gate). None of them check a sensitivity classification or filter content before the network call.

The organization already classifies mail using Microsoft Purview sensitivity labels (MIP/AIP). No code in this repository reads that signal: `mailbox-adapter.ts` only wraps Outlook categories (`item.categories.addAsync`, Graph `masterCategories`) and Purview **retention** labels (a different, records-management concept) — neither is a sensitivity classification. Office.js *does* expose a `sensitivityLabel.getAsync()` API (Mailbox 1.13), but only on **compose-mode** items (`MessageCompose`/`AppointmentCompose`) — not on an already-received, opened message (`MessageRead`), which is this add-in's actual use case (summarizing/analyzing existing mail). Graph's `internetMessageHeaders`/`msip_labels` is therefore still the only way to read a received message's label.

Constraints:
- Sensitivity labels are only readable via Microsoft Graph (`GraphAdapter`), not via Office.js/EWS (`OfficeJsAdapter`) — there is no MIP API in the Office.js surface.
- The organization wants a single global on/off switch, not a partial/degraded mode: when the feature is off, behavior must be byte-for-byte identical to today.
- The organization wants the block threshold and the label-name-to-level mapping to be configurable per tenant (label display names, and which levels count as "sensitive," vary by tenant).

## Decision

1. Add a boundary module, `src/taskpane/data-classification.ts`, exposing:
   - A graduated sensitivity scale: `"public" < "internal" < "confidential" < "secret"`.
   - `classifyLabel()` — resolves a detected label display name to a level via a built-in FR/EN default mapping, overridable per tenant via `config.json` (`sensitivityLabelMap`). Returns `"unknown"` when no label can be read or the name isn't recognized.
   - `scanForSensitiveContent()` — a client-side regex/keyword heuristic (API keys/tokens, IBAN/card numbers, "confidentiel"/"secret"/"NDA" keywords in FR/EN) used only as the fallback when no label is available.
   - `BlockedByClassificationError`, carrying a `reason` (`"label"` | `"content-heuristic"`) but never the matched content itself.
2. Add `GraphAdapter.getSensitivityLabel(messageId)`, reading `GET /me/messages/{id}?$select=internetMessageHeaders` and parsing the `msip_labels` header — within the already-baseline `Mail.Read` scope, so no new consent prompt. `OfficeJsAdapter` (EWS) has no equivalent and always reports "unavailable."
3. Add one shared gate, `assertSafeToSendToAI()`, called at every point an email enters the AI pipeline (`insights.classifyEmail`, `triage.classifyEmail` per item, `agent-loop.buildSystemPrompt`, and `agent-loop.executeTool` for `get_email_body`/`read_attachment`/list previews), with this logic:
   - `settings.purviewFilterEnabled === false` → no-op, current behavior unchanged.
   - Label resolves to a level at or above `blockThreshold` (default `"secret"`) → block.
   - Label resolves below the threshold → allow, treated as internal, no content scan.
   - No usable label (`"unknown"`) → run `scanForSensitiveContent`; block only on a hit.
4. Add a single global switch, `AddinSettings.purviewFilterEnabled` (default `true`), plus organization-level overrides in `OrgPolicy` (`purviewFilterEnabled`, `blockThreshold`, `sensitivityLabelMap`) via the existing `config.json` policy channel (`policy.ts`), reusing the existing lock/hide mechanism for `SettingsPanel.tsx`.
5. Surface blocks via a generic, non-leaking `MessageBar` in `ChatPanel.tsx`/`EmailInsightBanner.tsx`; `debugLog` only ever receives the `reason`/`ruleId`, never matched content or the label name.

## Rationale

- A single global switch (rather than per-adapter or per-feature toggles) keeps the mental model simple for the organization and guarantees "off" really means "unchanged legacy behavior" — no partial states to reason about.
- Gating on the label first (when available) respects the organization's own Purview taxonomy instead of reinventing classification client-side; the content heuristic is deliberately a *fallback*, not a replacement, since it can only ever be an approximation.
- Defaulting the block threshold to `"secret"` (rather than `"confidential"`) avoids surprising the organization with an aggressive default that blocks a large fraction of everyday "Confidential" mail; the threshold is explicitly configurable so a stricter organization can lower it via `config.json` without a code change.
- Because Office.js has no sensitivity-label API, EWS-only tenants can never read labels — treating that as `"unknown"` (heuristic-gated) rather than an automatic hard block (a fail-closed alternative was considered and rejected for v1, see Alternatives) avoids making Graph/NAA a hard prerequisite for any AI usage at all.
- Reusing the existing `config.json`/`OrgPolicy` channel (already used for `baseUrl`/`apiKey`/`model`) avoids introducing a second configuration mechanism.

## Consequences

### Positive
- Establishes, for the first time, an actual enforcement point preventing labeled-secret email content from reaching the AI endpoint.
- No new Graph consent prompt: label reads stay within the already-baseline `Mail.Read` scope.
- Tenant-specific label names and thresholds are configurable without a code change or redeploy of the add-in bundle (same-origin `config.json`).
- Turning the feature off is a true no-op — zero behavior change, zero performance cost — de-risking rollout.

### Negative / Trade-offs
- EWS-only tenants (no Graph/NAA configured) can never benefit from label-based blocking — they get heuristic-only coverage, which is inherently approximate (false negatives possible).
- The exact wire format of the `msip_labels` header can vary by MIP configuration; a validation spike against a real tenant is required before finalizing the parser, and any parse failure must degrade to `"unknown"` rather than throwing.
- Content heuristic scanning adds a small amount of client-side CPU work per AI call when the label is unresolvable.
- Three call sites must each remember to call the shared gate; a future caller that forgets it bypasses the check (mitigated by code review and the boundary-module test suite, not by a runtime-enforced single chokepoint).

### Neutral
- No new Graph scope or manifest permission is required.
- The default label→level mapping (FR/EN keyword matching) is a starting point, expected to be overridden per tenant via `sensitivityLabelMap`.

## Alternatives considered

### Fail-closed on "unknown" (block whenever the label can't be read)
- Description: treat any email without a readable label — including all EWS-only tenants — as blocked by default.
- Rejected because: it would make Microsoft Graph/NAA a hard prerequisite for any AI feature, which the organization did not ask for; heuristic-gating "unknown" cases was judged a better balance of usability and safety, with the block threshold and toggle still available for organizations that want to be stricter.

### Universal content-only filter in `ai-client.ts` (no label awareness)
- Description: a single regex/heuristic scan on every outgoing request, independent of any Microsoft classification signal.
- Rejected because: it ignores the organization's actual Purview taxonomy (the stated primary signal) and would either over-block (false positives on legitimate business terms) or under-block (anything not matching a hardcoded pattern) with no tenant-specific tuning.

### Per-adapter or per-feature toggle instead of one global switch
- Description: separate on/off switches for Graph vs. EWS, or per-tab (chat/insights/triage).
- Rejected because: the organization explicitly asked for one global, simple switch; per-feature nuance adds configuration surface without a clear benefit here.

## Implementation

- [ ] `src/taskpane/data-classification.ts` — `SensitivityLevel`, `classifyLabel`, `scanForSensitiveContent`, `BlockedByClassificationError`
- [ ] `mailbox-adapter.ts` — `GraphAdapter.getSensitivityLabel`, `OfficeJsAdapter` returns unavailable
- [ ] `settings.ts` — `purviewFilterEnabled` (default `true`)
- [ ] `policy.ts` — `purviewFilterEnabled`, `blockThreshold`, `sensitivityLabelMap` on `OrgPolicy`
- [ ] `assertSafeToSendToAI()` wired into `insights.ts`, `triage.ts`, `agent-loop.ts` (`buildSystemPrompt` + `executeTool`)
- [ ] `SettingsPanel.tsx` toggle (respecting locked/hidden policy fields)
- [ ] `ChatPanel.tsx` / `EmailInsightBanner.tsx` — generic `MessageBar` on `BlockedByClassificationError`
- [ ] Unit tests (`data-classification.test.ts`, adapter/insights/triage/agent-loop additions), ≥80% coverage on the new boundary module
- [ ] Manual sideload validation against a real tenant's `msip_labels` header format before finalizing the parser

## References

- [Sensitivity labels in Microsoft Purview Information Protection](https://learn.microsoft.com/purview/sensitivity-labels)
- Related ADR: [ADR-001](ADR-001-naa-graph-replaces-ews-callback-tokens.md) (Graph/NAA is the prerequisite for label reads)
