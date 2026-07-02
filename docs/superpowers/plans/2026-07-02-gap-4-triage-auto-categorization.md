# Plan — Gap #4: triage & automatic categorization (manageable rules)

> Goal (major feature): classify emails into **folders and/or categories** automatically,
> with **assignment rules** the user creates, updates, and deletes — assisted by the LLM.

## Technical reality (honest)

An add-in **cannot** classify mail server-side on receipt without the mailbox being open.
"Real" automation on receipt requires a **backend + Graph change notifications (webhooks)**,
out of scope for an add-in. What the add-in can do:
- **On-demand / batch triage**: "Sort my inbox now" → classifies the last N messages.
- **`OnMessageRead` event-based activation**: suggest/apply a rule when a mail is opened.
- **On compose**: not relevant here.

v1 = **on-demand triage + `OnMessageRead` event**; server-side auto-receipt is noted as a separate
backend evolution.

## Graph writes → scope elevation

Moving a mail and writing categories requires **`Mail.ReadWrite`** (currently `Mail.Read`).
**Destructive** operations (move) → **confirmation** via `Office.context.ui.displayDialogAsync`
(outside the iframe, anti-clickjacking, see B3) before batch application.

## Approach

1. **Rule model**: `Rule { id; name; when: string (natural language); action: { folder?: string; categories?: string[] } }`,
   stored in `roamingSettings` (key `triageRules`, JSON; watch the 32 KB limit → few rules,
   or compact storage).
2. **Classification**: the LLM evaluates an email against the rules (semantic matching) and proposes
   an action; the user confirms (review mode) or enables auto-apply.
3. **Application**: `move_email` (Graph `POST /me/messages/{id}/move`), `apply_categories`
   (Graph `PATCH /me/messages/{id}` `{categories}` or Office.js for the current item).
4. **Rule management**: new CRUD tab/panel + LLM-assisted creation/update
   ("create a rule: vendor invoices → Finance folder + Invoice category").

## Files

- `src/taskpane/office-auth.ts` — `Mail.ReadWrite` scope.
- `src/taskpane/triage-rules.ts` — **new**: `Rule` type, `roamingSettings` CRUD.
- `src/taskpane/mailbox-adapter.ts` — `listFolders()`, `moveEmail(id, folderId)`, `applyCategories(id, cats)` (Graph); EWS degrades cleanly.
- `src/taskpane/triage.ts` — **new**: `classifyEmail(email, rules, settings)` (LLM), `runTriage(...)` (batch + confirmation).
- `src/taskpane/agent-loop.ts` — tools `list_folders`, `move_email`, `apply_categories`, `list_rules`, `upsert_rule`, `delete_rule`.
- `src/taskpane/components/RulesPanel.tsx` — **new**: rules CRUD.
- `src/commands/commands.ts` / manifest — `OnMessageRead` event (optional v1.1).
- Associated tests.

---

### Task 1 — Rule model + persistent CRUD

- [ ] `triage-rules.ts`: `Rule` type, `loadRules()/saveRules()` (roamingSettings), `upsertRule/deleteRule`.
- [ ] Tests: CRUD round-trip, invalid JSON → degrades cleanly.
- [ ] Commit `feat: triage rule model with roamingSettings CRUD`.

### Task 2 — Mailbox writes (scope + move + categories)

- [ ] `GRAPH_SCOPES` += `Mail.ReadWrite`.
- [ ] `GraphAdapter.listFolders` (`GET /me/mailFolders?$top=100`), `moveEmail` (`POST /me/messages/{id}/move` `{destinationId}`), `applyCategories` (`PATCH /me/messages/{id}` `{categories}`). Mocked `fetch` tests (URL, method, body).
- [ ] `OfficeJsAdapter`/`Unavailable`: degrade (clear message; the current item can keep `categories.addAsync`).
- [ ] Commit `feat: Graph folder move + category write`.

### Task 3 — LLM classification + confirmation

- [ ] `triage.ts`: `classifyEmail(email, rules, settings): Promise<{ruleId; folder?; categories?}|null>` (structured prompt, validated JSON output). `runTriage(items, rules, {autoApply})`: if `autoApply=false`, returns proposals; otherwise **grouped confirmation via `displayDialogAsync`** before `moveEmail`/`applyCategories`.
- [ ] Tests: mocked matching → correct proposal; invalid JSON → clear error; review mode applies nothing without confirmation.
- [ ] Commit `feat: LLM email classification against rules`.

### Task 4 — Agent tools for rules & actions

- [ ] `agent-loop.ts`: tools `list_folders`, `move_email`, `apply_categories` (destructive → go through confirmation), `list_rules`, `upsert_rule`, `delete_rule`.
- [ ] The system prompt describes these capabilities and requires confirmation before moving.
- [ ] `executeTool` tests for each tool.
- [ ] Commit `feat: agent tools for triage rules and mailbox actions`.

### Task 5 — Rule management panel

- [ ] `RulesPanel.tsx`: list + create/edit/delete (Fluent v9). "Sort now" button → `runTriage` (review mode by default). Assisted creation: natural-language field → `upsert_rule` via LLM.
- [ ] Component tests: CRUD UI, "Sort now" triggers classification.
- [ ] Commit `feat: rules management panel + on-demand triage`.

### Task 6 (optional) — `OnMessageRead` event

- [ ] Manifest: declare an `OnMessageRead` `LaunchEvent` → suggest the applicable rule for the opened mail.
- [ ] Commit `feat: suggest triage rule on message read`.

## Out of scope (requires a backend)

Auto-sorting **on server-side receipt** (Graph subscriptions/webhooks + hosted service) — separate
evolution. Automatic rule learning from behavior.

## Order

Task 1 → 2 → 3 → 4 → 5 (→ 6 optional).
