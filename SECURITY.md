# Security Policy

## Reporting a vulnerability

Please **do not** open a public GitHub issue for a suspected security
vulnerability. Instead, use GitHub's private disclosure process:

**Security tab → Report a vulnerability** (GitHub Security Advisories) on
this repository.

Include, if known: affected version/commit, reproduction steps, impact, and
any suggested fix. You should get an acknowledgement within a few days.

## Scope notes specific to this project

This is an Office Add-in (client-side only, no backend):

- **API keys / AI endpoint credentials** are stored in
  `Office.context.roamingSettings` and sent only to the user-configured AI
  base URL — never logged, never sent anywhere else. If you find a path
  where a key or mailbox content is logged or sent to an unintended
  destination, that's a valid report.
- The Entra application (client) ID in `src/taskpane/config.ts` is a
  **public** identifier by design (see
  [ADR-001](adr/ADR-001-naa-graph-replaces-ews-callback-tokens.md)), not a
  secret — reporting its presence in the repo is not necessary.
- Mailbox access is delegated (the signed-in user's own mailbox only) via
  Microsoft Graph (NAA) or EWS — a report demonstrating access beyond the
  authenticated user's own mailbox is high priority.
- The `config.json` organization-policy mechanism
  (`docs/deployment.md`) is an unauthenticated, same-origin static file —
  by design it is **not** a mechanism for distributing real secrets (see the
  warning in that doc); please don't report "the enforced API key is visible
  client-side" as it's a documented, accepted limitation.

## Supported versions

This project ships continuously from `main`; only the latest released tag
is supported with security fixes.
