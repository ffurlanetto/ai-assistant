# Contributing to ai-assistant

Thanks for considering a contribution. This is an Office Add-in (Outlook
task pane) — TypeScript, React 18, Fluent UI v9.

## Development setup

```bash
npm install
npx office-addin-dev-certs install   # once per machine — HTTPS dev certs
npm run start                        # sideload in desktop Outlook
```

Node `22.11.0` is pinned in `.tool-versions` (`asdf install` if you use asdf).

## Before opening a PR

All of these must pass locally (they're also enforced in CI, see
`.github/workflows/quality-gate.yml`):

```bash
npm run test          # Vitest unit tests
npm run lint           # ESLint (office-addin-lint), zero warnings
npx tsc --noEmit       # TypeScript, zero errors
npm run build          # production bundle
```

New code:

- Office.js calls belong only in the boundary modules (`office-mail.ts`,
  `office-auth.ts`, `mailbox-adapter.ts`) — components never import
  `office-js` directly (this is what makes the boundary mockable in tests).
- Test naming: `[Subject]_[Scenario]_[ExpectedResult]`.
- No secrets, API keys, or credentials in source — the AI base URL/API key
  are user-supplied at runtime via Settings, never hardcoded.

Full coding standards (error handling, logging, security checklist, Office
Add-in specific patterns) are in [`CLAUDE.md`](CLAUDE.md) — read Part A
(universal) and Part B3 (this project's stack conventions) before a
non-trivial change.

## Commit messages

[Conventional Commits](https://www.conventionalcommits.org/):
`type(scope): short imperative description` — types: `feat`, `fix`, `docs`,
`test`, `refactor`, `chore`, `security`, `perf`.

## Architectural changes

A change to the mailbox adapter strategy, auth flow, deployment pipeline, or
similar structural decision should come with an ADR in `docs/adr/` (see
`docs/adr/README.md` for the process and existing examples).

## Reporting bugs / requesting features

Open a GitHub issue. For anything that looks like a security vulnerability,
see [`SECURITY.md`](SECURITY.md) instead — please don't file it as a public
issue.

## Pull requests

- Keep PRs focused — one logical change per PR.
- Include or update tests for any behavior change.
- A human reviews the full diff before merge, even when CI is green.
