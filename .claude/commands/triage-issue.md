---
description: Turn an external contributor's GitHub issue into the missing plan + linked ticket — never implements
---

Produce the plan that a GitHub issue is missing, when someone opened it without going through the
usual plan-before-code workflow. **Never write code** — only the plan, plus the issue update that
establishes the shared reference.

Expected argument (`$ARGUMENTS`): a GitHub issue number in `ffurlanetto/ai-assistant`.

**Steps**

1. **Read the issue in full** — title, body, labels, and comments — via the available GitHub tools.
   Work from what the issue actually says, not from its title alone.
2. **Check for an existing plan** covering the same request under `docs/superpowers/plans/`. If one
   exists, do not create a second: link the issue to it instead (retitle to `AI-NNN: <title>`,
   comment with a link to the plan document, apply labels) and stop there.
3. **Determine the next free ticket number** — `NNN` = one past the highest `AI-NNN` already used
   across issues and plan documents.
4. **Verify the actual behavior of the code involved before writing anything.** An issue reports a
   symptom and often guesses at a cause; read the relevant module and confirm what really happens.
   Never carry an unverified assumption from the issue into the plan — a plan built on a wrong
   premise costs more than the triage saved.
5. **Write the plan in the `/plan` format** (Context, Scope, Implementation steps, Required tests,
   Acceptance criteria, Risks & trade-offs, Documentation) as
   `docs/superpowers/plans/YYYY-MM-DD-<slug>.md`.
6. **Assess the issue against the project's own constraints before proposing anything** — the
   performance budget and its measurement table (A10), the accepted exceptions in A5/A8, the
   Office add-in standards in B3, and the code-split modules that are load-bearing and silently
   reversible. If the request conflicts with one of them, say so in the plan's Risks section rather
   than planning around it silently.
7. **Update the GitHub issue:** retitle to `AI-NNN: <title>`, comment with a link to the plan
   document, and apply the type/priority labels (conventions in B8).
8. **Present the plan and wait for explicit approval** (`ok` / `proceed` / `go` / `approved` / `✓`)
   before committing and pushing the plan document. The retitle and the comment can happen
   immediately — that is triage, not implementation — but never the commit of the plan itself.

✅ Awaiting approval before any commit of the plan.

Issue to triage: $ARGUMENTS
