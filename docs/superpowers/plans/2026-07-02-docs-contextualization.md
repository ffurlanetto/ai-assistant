# Plan — Contextualize the documentation to the project & remove the bootstrap

> Goal: turn the generic "Claude Code Template" docs into **ai-assistant** (Outlook add-in)
> product documentation, remove template artifacts and any reference to the
> bootstrap. Decisions made: **full purge + project rewrite**; **keep only the
> `office-addin` preset**.
>
> Nature: documentation (no TDD). Each task = edit + `grep` verification.
> Final cross-cutting check mandatory. Dedicated commits per task.

## Observed state

- `README.md`: describes "Claude Code Template" (workflow, 21 presets, `init.sh`, `/bootstrap`, `.template-version`) — nothing about ai-assistant.
- `SETUP.md`: template's "Usage Guide v2.0" (template structure, 2-minute bootstrap).
- `VERSION`, `.claude/.template-version`: template versioning.
- `.claude/commands/bootstrap.md`: `/bootstrap` command.
- `.claude/presets/*`: 21 stack presets (only `office-addin.md` concerns the project).
- `CLAUDE.md`: A7 lists `/bootstrap`; **B3** is a generic copy-paste preset block
  ("Copy-paste this block", "injected by init.sh", `manifest.xml` while the project uses
  the unified `manifest.json`, Excel examples, `yo office`, `<project>`/`<company>` placeholders);
  B4 mentions `validate manifest.xml`.
- `docs/adr/README.md`: already contextualized ("ADR Index — ai-assistant"). OK.
- `docs/deployment.md`, `docs/specs/SPEC-TEMPLATE.md`: to verify (probably OK / legitimate template).
- `init.sh`, `INSTALL-DEV.md`, `INSTALL-AGENT.md`: **absent** (already removed).

---

### Task 1 — Rewrite `README.md` for ai-assistant

**File.** `README.md` (full rewrite).

**Target content** (sections):
- Title + pitch: an Outlook add-in for AI-powered email assistance (summary, reply drafting, folder
  sorting, categorization) via any OpenAI-compatible API. Source: `CLAUDE.md` B1.
- **Features**: chat contextualized on the current mail (ItemChanged), mailbox access via
  Graph/NAA (Exchange Online) with EWS fallback (on-prem), summary/draft/search via tools.
- **Prerequisites**: Node 22 (`.tool-versions`), Outlook (web/Windows/Mac), HTTPS dev certs.
- **Install & dev**: `npm install`, `npx office-addin-dev-certs install`, `npm run start`
  (taken from B4, nothing invented).
- **Commands**: test / lint / tsc / build / validate / stop (from B4).
- **Architecture**: real `src/taskpane/*` tree + role of the boundary modules
  (`office-mail.ts`, `office-auth.ts`, `mailbox-adapter.ts`, `ai-client.ts`, `settings.ts`) —
  taken from B5.
- **Configuration**: Base URL + API key + model via `roamingSettings`; `GRAPH_CLIENT_ID`.
- **Deployment**: link to `docs/deployment.md`.
- **Dev conventions**: link to `CLAUDE.md`.

**Constraints.** No mention of template/bootstrap/init.sh/21 stacks/`.template-version`.
Invent nothing: every command/path must exist in the repo (verify against `package.json`
scripts and the `src/` tree).

**Check.** `grep -niE "template|bootstrap|init\.sh|preset|\.template-version" README.md` → 0 results.

**Commit.** `docs: rewrite README for ai-assistant, drop template/bootstrap content`

---

### Task 2 — Remove template artifacts

**Removals** (`git rm`):
- `SETUP.md`
- `VERSION`
- `.claude/.template-version`
- `.claude/commands/bootstrap.md`
- The 20 irrelevant presets in `.claude/presets/` (everything except `office-addin.md`):
  `dotnet-aspnet, flutter, frontend-angular, frontend-react, frontend-vue, frontend, go,
  java-quarkus, java-spring-gradle, java-spring, k8s-operator, monorepo-nx, monorepo-turborepo,
  monorepo, nestjs, python-fastapi, rails, react-native, rust, sre`.

**Keep**: `.claude/presets/office-addin.md`, `.claude/commands/{adr,plan,review,security-audit,debug}.md`,
`docs/specs/SPEC-TEMPLATE.md` (legitimate spec template), `docs/adr/README.md`.

**Check.** `ls .claude/presets/` → only `office-addin.md`; the removed files no longer exist;
`git status` consistent.

**Commit.** `chore: remove template scaffolding (SETUP, VERSION, bootstrap cmd, unused presets)`

---

### Task 3 — Contextualize `CLAUDE.md`

**File.** `CLAUDE.md`.

**Edits:**
1. **A7 (slash commands)**: remove the `/bootstrap` line. Same for any other `/bootstrap` mention.
2. **B3**:
   - Remove the template meta-text: "Copy-paste this block into the B3 section… then adapt",
     "Content injected by `init.sh` from `.claude/presets/<stack>.md`".
   - Replace the **`manifest.xml`** baseline (the `OfficeApp` XML block) with a description of the
     project's actual **unified `manifest.json`** (or a reference to `manifest.json` without duplicating the XML).
   - Remove the unused **Excel** examples (`Excel.run`, workbook) and `yo office` / Yeoman;
     keep the actually relevant Outlook/mail patterns.
   - Replace the `<project>`/`<company>`/`<description>`/`<your-support-url>` placeholders with the
     project's actual values (ai-assistant) or remove them.
   - Fix `validate manifest.xml` → `validate manifest.json`.
3. **B4**: `npx office-addin-manifest validate manifest.xml` → `manifest.json`.
4. **B5**: check the tree (already close to reality); fix `manifest.xml` → `manifest.json`
   if present.

**Constraints.** Don't alter Part A (common kernel) beyond the `/bootstrap` line. Keep the
B3 standards that are actually applicable (Office.js boundary separation, Vitest tests, Fluent v9).

**Check.** `grep -niE "bootstrap|manifest\.xml|yo office|<project>|<company>|Excel\.run|injected by" CLAUDE.md`
→ 0 results.

**Commit.** `docs: contextualize CLAUDE.md to ai-assistant (manifest.json, drop bootstrap/Excel/yo)`

---

### Task 4 — Cross-cutting check + ancillary docs

**Actions:**
- Scan the whole repo (excluding `node_modules`, `.superpowers/`, `docs/superpowers/plans|specs`) for
  leftovers:
  `grep -rniE "bootstrap|init\.sh|\.template-version|Claude Code Template|<project>|<company>|manifest\.xml|yo office"`.
  Fix every remaining occurrence.
- Re-read `docs/deployment.md`: confirm it's ai-assistant-specific (no template
  placeholder); fix if needed.
- Verify nothing references a removed file (SETUP.md, VERSION, removed presets) in the
  kept docs (`README.md`, `CLAUDE.md`, `.claude/commands/*`, `docs/**`).

**Check.** The cross-cutting `grep` above returns 0 results (excluding session
`.superpowers/` artifacts and historical plans/specs).

**Commit.** `docs: remove dangling template references across docs`

---

## Points of attention

- The global `/bootstrap` preset (Claude Code skill) remains available in the tool; we only remove
  its **project-specific references** — this is intentional.
- `docs/specs/SPEC-TEMPLATE.md` is a useful **spec template**: kept (it's not
  bootstrap).
- Don't touch the historical ADRs or the `docs/superpowers/` specs/plans (work traces).

## Order

Task 1 (README) → Task 2 (removals) → Task 3 (CLAUDE.md) → Task 4 (cross-cutting check).
