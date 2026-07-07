# ADR-001: Use Nested App Authentication (NAA) + Microsoft Graph for mailbox-wide access, retaining EWS only as an on-premises fallback

**Date:** 2026-07-01
**Status:** Accepted
**Deciders:** ffurlanetto
**Component(s):** `src/taskpane/mailbox-adapter.ts` (`detectAdapter`, `OfficeJsAdapter`, `GraphAdapter`), new `src/taskpane/office-auth.ts`, `settings.ts`, `SettingsPanel.tsx`, `manifest.json`

---

## Context

The add-in needs mailbox-wide read access (list / search / fetch body) for the AI agent tools. `detectAdapter` currently acquires a REST token via `Office.context.mailbox.getCallbackTokenAsync({ isRest: true })` and, when that fails, falls back to `OfficeJsAdapter`, which issues EWS requests through `Office.context.mailbox.makeEwsRequestAsync`.

On Exchange Online both legacy paths are now dead:

- **Callback tokens and Exchange user identity tokens are turned off across all Microsoft 365 tenants** (confirmed in Microsoft Learn). So `getCallbackTokenAsync` returns no usable token and the add-in falls back to EWS.
- **EWS is being retired for Exchange Online**, and `makeEwsRequestAsync` additionally requires the `read/write mailbox` permission. Even with that permission, EWS is not a supported long-term path for Exchange Online.

Observed symptom: the AI model correctly emits tool calls, but every mailbox tool returns `Tool error: …` from the failing EWS request, and the model gives up after several retries. The failure is silent because there is no diagnostic logging on the mailbox boundary.

The only Microsoft-supported replacement for delegated user mail access from an Office Add-in is **Nested App Authentication (NAA)** using MSAL.js (`@azure/msal-browser`, `createNestablePublicClientApplication`), which acquires a **delegated** Microsoft Graph token for the signed-in user.

A hard constraint from the product side: the solution must minimize per-company configuration and must operate on the user's own permissions (no access to other users' mailboxes, no per-tenant app deployment).

## Decision

1. Introduce a boundary module `office-auth.ts` that acquires a delegated Microsoft Graph access token via NAA/MSAL (`acquireTokenSilent`, falling back to `acquireTokenPopup` on `InteractionRequiredAuthError`), scoped to the minimum `Mail.Read` (plus `User.Read`).
2. Change `detectAdapter` to try the **Graph path first** (NAA token → `GraphAdapter`).
3. **Retain `OfficeJsAdapter` (EWS) strictly as a fallback**, used only when no Graph client ID is configured (the on-premises Exchange scenario, where callback tokens and EWS still function).
4. Register a **single multi-tenant** Entra application; the client ID is stored in `Office.context.roamingSettings` (it is a public identifier, not a secret) and entered by the user in `SettingsPanel`.
5. When neither Graph nor EWS is available, **degrade gracefully**: current-item features (summarize the open email, draft, reply — all pure Office.js) keep working, and the mailbox-wide tools return a clear "connect your account" message instead of an error.

## Rationale

- NAA is the **only** supported mechanism for delegated Graph access from an Office Add-in after the token deprecations; there is no viable "do nothing" option for mailbox-wide access on Exchange Online.
- **Delegated** scopes satisfy the "user permissions only" constraint: the token represents the signed-in user and exposes only their own mail.
- A **single multi-tenant** registration means the company does not deploy or register anything; `Mail.Read` (delegated) is user-consentable by default, so onboarding is a one-time per-user consent click (or a one-time tenant-admin grant where user consent is disabled).
- Keeping EWS as a **narrow fallback** preserves on-premises Exchange support (where EWS remains valid) without spending effort maintaining it as a primary path.
- Graceful degradation keeps the core value (per-item summarize/draft/reply) working with **zero** registration, so companies unwilling to consent still get a functional add-in.

## Consequences

### Positive
- Mailbox-wide list/search works again on Exchange Online through a supported, future-proof API.
- Access is strictly scoped to the signed-in user's own mailbox (`Mail.Read` delegated).
- One registration serves all tenants; no per-company code or deployment.
- Core per-item features remain usable with no authentication at all.

### Negative / Trade-offs
- Requires a one-time Entra app registration (developer) and per-user (or per-tenant-admin) consent.
- Adds a runtime dependency, `@azure/msal-browser`, and its bundle-size cost.
- Two code paths (Graph + EWS fallback) must both be maintained and tested.
- Tenants that disable user consent need an admin action before the search feature works.

### Neutral
- `manifest.json` must list `graph.microsoft.com` as a valid domain; the NAA requirement set applies.
- No `WebApplicationInfo` / legacy SSO block is added — NAA does not use it.

## Alternatives considered

### Keep EWS via `makeEwsRequestAsync` (raise permission to `ReadWriteMailbox`)
- Description: bump the manifest permission and continue using EWS.
- Rejected because: EWS is being retired for Exchange Online and the underlying callback/identity tokens are already off tenant-wide; this would be building on a deprecated, soon-removed foundation.

### Legacy Office SSO (`getAccessToken` / `WebApplicationInfo`)
- Description: use the older Office SSO token exchange (on-behalf-of flow).
- Rejected because: Microsoft is replacing it with NAA; it still requires an app registration (same onboarding cost) plus a middle-tier for the OBO exchange — more moving parts, no benefit.

### App-only / application Graph permissions
- Description: a daemon-style app with application `Mail.Read`.
- Rejected because: it grants access to *all* mailboxes, requires tenant-admin consent everywhere, and violates the "user permissions only" constraint.

## Implementation

- [ ] `npm install @azure/msal-browser` (pinned version)
- [ ] `src/taskpane/office-auth.ts` — `getGraphToken()` via NAA (silent → popup fallback), scopes `["Mail.Read", "User.Read"]`
- [ ] `settings.ts` — add `graphClientId` (and optional `forceGraph`); `SettingsPanel.tsx` — add the field
- [ ] `mailbox-adapter.ts` — `detectAdapter` tries Graph first, EWS fallback only when no client ID is set
- [ ] Graceful-degrade messaging for mailbox-wide tools when unauthenticated
- [ ] `manifest.json` — add `graph.microsoft.com` to valid domains
- [ ] Validation tests (mock MSAL: silent success / interaction-required→popup / failure→null; `detectAdapter` branch selection)
- [ ] Documentation updated (README / CLAUDE.md B-sections as needed)

## References

- [Enable SSO in an Office Add-in with nested app authentication](https://learn.microsoft.com/office/dev/add-ins/develop/enable-nested-app-authentication-in-your-add-in)
- [Use the Microsoft Graph REST API from an Outlook add-in](https://learn.microsoft.com/office/dev/add-ins/outlook/microsoft-graph)
- [Understanding Outlook add-in permissions](https://learn.microsoft.com/office/dev/add-ins/outlook/understanding-outlook-add-in-permissions)
- Official sample: [Outlook-Add-in-SSO-NAA](https://github.com/OfficeDev/Office-Add-in-samples/tree/main/Samples/auth/Outlook-Add-in-SSO-NAA)
- Related ADRs: none (first ADR)
