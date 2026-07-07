# ADR-004: Publish this repository as public, MIT-licensed open source

**Date:** 2026-07-07
**Status:** Accepted
**Deciders:** ffurlanetto
**Component(s):** `LICENSE`, `CONTRIBUTING.md`, `SECURITY.md`, `CODE_OF_CONDUCT.md`, `README.md`,
`.gitleaks.toml`

---

## Context

`package.json` already declared `"license": "MIT"`, but there was no `LICENSE` file, no
contribution/security process, and the repository was private. Making a repository public is, in
practice, irreversible — clones and forks persist even if visibility is later reverted — so the
decision needed an explicit review of what ships in the public history, not just what ships in
`HEAD`.

## Decision

1. Add the missing OSS scaffolding: `LICENSE` (MIT), `CONTRIBUTING.md`, `SECURITY.md` (private
   vulnerability disclosure via GitHub Security Advisories), `CODE_OF_CONDUCT.md` (Contributor
   Covenant 2.1).
2. Add `.gitleaks.toml` with a single documented allowlist entry for the one known finding: the
   Entra multi-tenant **client ID** in `src/taskpane/config.ts` — a public identifier by design
   (ADR-001), not a secret. `gitleaks/gitleaks-action@v2` now runs this scan on every PR/push
   (ADR-003) and will also be the ongoing guard against a *real* secret landing in history after
   the repo goes public.
3. Run a full-history secret scan (`gitleaks detect --log-opts="--all"`, all 89 commits at the time
   of this ADR) before recommending publication — **zero real findings**, confirmed independently
   of the allowlist.
4. Refresh `README.md` (architecture had drifted since Axis 1–3 shipped) so a first-time external
   reader gets an accurate picture, plus badges and links to the new docs.
5. **Visibility change itself is out of scope for automation**: no tool available in this session
   can flip an existing GitHub repository from private to public — this is a deliberate one-way
   door left to a human. This ADR records the decision to publish; the actual GitHub
   Settings → Danger Zone → Change visibility action is a manual follow-up step by the repo owner.

## Rationale

- A secret scan across full history, not just the working tree, is the only way to have confidence
  before a one-way action — `grep`-ing `HEAD` would miss anything committed and later removed.
- Reusing the already-accepted npm-audit exception (CLAUDE.md A5) and the Docker/CI ADRs (ADR-002,
  ADR-003) means an external reader auditing this repo finds the same "why" the internal team had,
  rather than silence on known trade-offs — important for a public repo where the audience can't
  ask the author directly.
- Not attempting to script the visibility flip avoids an agent silently taking an irreversible,
  organization-visible action; CLAUDE.md's own risk posture (and this project's Auto Mode
  guidance) treats exactly this class of action as requiring a human in the loop.

## Follow-up (manual, by the repo owner)

- [ ] Re-run the secret scan one more time immediately before flipping visibility, in case new
      commits landed after this ADR.
- [ ] GitHub → Settings → Danger Zone → Change repository visibility → Public.
- [ ] Decide the copyright holder name in `LICENSE` if `ffurlanetto` should instead be an
      organization/legal entity.
