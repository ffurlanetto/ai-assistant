# Plan — Translate the application and documentation to English

> Goal: put **all** of the application and documentation (including plans and ADRs) in English, the
> project's single language. Observation: the app is already ~99% English; French only remains in
> a few recent UI strings and part of the docs.
>
> Nature: translation (no logic changed). `npm run test` + `npx tsc --noEmit` + `npm run lint`
> green before every code commit. Dedicated commits per task.

## Observed scope

**Application (residual French)** — only `src/taskpane/components/ChatPanel.tsx`:
- `"Connecter le compte"` (button, line ~207)
- `"Connexion échouée. Réessayez."` (×2, lines ~109 and ~114)
- Dependent tests: `tests/components/ChatPanel.test.tsx` (assertions `/connecter le compte/i`, `/connexion échouée/i`).
- No French code comments detected (accent + French-word heuristic → 0 outside these strings).

**Docs already in English (no action, verify only)**: `docs/adr/ADR-001-*.md`,
`docs/adr/README.md`, `docs/specs/SPEC-TEMPLATE.md`, and the `docs/superpowers/{plans,specs}/2026-06-*`
+ `2026-06-30-*`.

**Docs in French (to translate)**:
- `docs/deployment.md`
- `docs/superpowers/specs/2026-07-02-live-email-context-design.md`
- `docs/superpowers/specs/2026-07-02-graph-naa-auth-flow-design.md`
- `docs/superpowers/plans/2026-07-02-live-email-context.md`
- `docs/superpowers/plans/2026-07-02-graph-naa-auth-flow.md`
- `docs/superpowers/plans/2026-07-02-followups.md`
- `docs/superpowers/plans/2026-07-02-docs-contextualization.md`
- `docs/superpowers/plans/2026-07-02-corporate-theme.md`
- `docs/superpowers/plans/2026-07-02-translate-to-english.md` (this file)

---

### Task 1 — Translate the application's UI strings

**Files:**
- Modify: `src/taskpane/components/ChatPanel.tsx`
- Test: `tests/components/ChatPanel.test.tsx`

- [ ] **Step 1: Update the test assertions (expected failure)**

In `tests/components/ChatPanel.test.tsx`, replace the French regexes with English:
- `/connecter le compte/i` → `/connect account/i` (all occurrences)
- `/connexion échouée/i` → `/connection failed/i`

- [ ] **Step 2: Run, verify failure**

Run: `npm run test -- tests/components/ChatPanel.test.tsx -t "Connect"`
Expected: FAIL — the component still renders the French label.

- [ ] **Step 3: Translate the strings in `ChatPanel.tsx`**

Exact mapping:
- `"Connecter le compte"` → `"Connect account"`
- `"Connexion échouée. Réessayez."` → `"Connection failed. Please try again."` (both occurrences)

Verify that the banner's static text (`"Connect your account to search your mailbox."`) is already
in English (unchanged).

- [ ] **Step 4: Run tests + tsc + lint**

Run: `npm run test && npx tsc --noEmit && npm run lint`
Expected: green suite, zero type errors, zero warnings.

- [ ] **Step 5: Verify no French remains in src**

Run: `grep -rnE "[éèêàùçâîô]" src/`
Expected: 0 results.

- [ ] **Step 6: Commit**

```bash
git add src/taskpane/components/ChatPanel.tsx tests/components/ChatPanel.test.tsx
git commit -m "i18n: translate remaining French UI strings to English

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

### Task 2 — Translate `docs/deployment.md`

**Files:**
- Modify: `docs/deployment.md`

- [ ] **Step 1: Translate the content**

Translate all the French prose to English, **preserving**: heading structure, code blocks,
commands, URLs, file paths, and technical meaning. Don't paraphrase beyond translation.

- [ ] **Step 2: Verify**

Run: `grep -nE "[éèêàùçâîô]" docs/deployment.md`
Expected: 0 results.

- [ ] **Step 3: Commit**

```bash
git add docs/deployment.md
git commit -m "docs: translate deployment guide to English"
```

---

### Task 3 — Translate the 2026-07-02 specs & plans

**Files:** the 8 `docs/superpowers/{specs,plans}/2026-07-02-*.md` files listed in the scope
(including this plan `2026-07-02-translate-to-english.md`).

- [ ] **Step 1: Translate each file**

For each one, translate the French prose to English, **preserving**: titles, section order,
code blocks (identical, not translated), paths, function/test names, tables, and the plans'
"For agentic workers" header. Only translate narrative text; don't change the meaning.

- [ ] **Step 2: Verify file by file**

Run: `grep -lrE "[éèêàùçâîô]" docs/superpowers/plans docs/superpowers/specs`
Expected: 0 files listed.

- [ ] **Step 3: Commit**

```bash
git add docs/superpowers/plans docs/superpowers/specs
git commit -m "docs: translate 2026-07-02 specs and plans to English"
```

---

### Task 4 — Cross-cutting verification

**Actions:**
- Scan the whole repo (excluding `node_modules`, `.superpowers/` session scratch) for residual
  French:
  `grep -rnE "[éèêàùçâîô]" --exclude-dir=node_modules --exclude-dir=.superpowers . | grep -vE "^\./(package-lock|CHANGELOG)"`.
  Handle every occurrence (watch for false positives: proper nouns, rare accented English words).
- Check `manifest.json`'s display strings (name/description/labels): confirm English.
- Confirm that the ADRs (`docs/adr/*`) and `CLAUDE.md` are in English (no change
  expected, just a check).

**Final check.** The cross-cutting `grep` only returns justified false positives (no French content).

**Commit.** (if fixes needed) `docs: remove residual French across repo`

---

## Points of attention

- **Session scratch**: `.superpowers/sdd/*` (briefs/reports) is git-ignored and ephemeral —
  out of scope, don't translate.
- **Interaction with the docs-contextualization plan**: the latter rewrites `README.md`/`CLAUDE.md`
  (already English); if it's executed, write directly in English. The two plans are
  independent; avoid touching the same file twice.
- **Terminology consistency**: keep technical terms unchanged (Graph, NAA, EWS, adapter,
  task pane, roamingSettings).
- Translation = same meaning, never a rewording that alters a requirement or a test name.

## Order

Task 1 (app + tests) → Task 2 (deployment) → Task 3 (specs/plans) → Task 4 (cross-cutting check).
