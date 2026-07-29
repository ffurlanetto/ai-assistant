# ai-assistant

[![Quality Gate](https://github.com/ffurlanetto/ai-assistant/actions/workflows/quality-gate.yml/badge.svg)](https://github.com/ffurlanetto/ai-assistant/actions/workflows/quality-gate.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

AI-powered Outlook add-in (task pane) for email summarization, reply drafting, folder sorting,
category labelling, triage rules, follow-up tasks, and a mailbox dashboard — driven by any
OpenAI-compatible API.

---

## Features

- **Contextual chat on the current email** — the chat panel tracks `ItemChanged` and keeps the
  conversation grounded in whichever message is open in the reading pane / compose surface.
- **Mailbox access via Microsoft Graph (NAA)** — when a Graph client ID is configured, the add-in
  authenticates with Nested App Authentication for full mailbox access (search, read across
  folders). Falls back to **EWS** (limited, on-premises Exchange) when Graph/NAA is unavailable —
  see [ADR-001](docs/adr/ADR-001-naa-graph-replaces-ews-callback-tokens.md).
- **AI tools** — summarize the current email, draft a reply, suggest a target folder, and suggest
  categories, all backed by an agent loop that can call mailbox tools.
- **Email insights** — on-demand or auto (opt-in) urgency/intent classification, rendered as a
  banner with suggested actions and asks.
- **Triage rules** — user-defined rules that classify and act on incoming mail (categorize, move,
  flag) with a confirm-before-apply flow.
- **Follow-up tasks** — turn an email into a tracked, locally-persisted task with an optional due
  date, from the insight banner or the Tasks panel.
- **Mailbox dashboard** — unread count, needs-reply queue, today's meetings, category breakdown,
  plus an on-demand AI "summarize my day" digest.
- **Conversation history** — resume a previous chat grounded in the same email.
- **Bring your own model** — any OpenAI-compatible `/chat/completions` endpoint (OpenAI, Azure
  OpenAI, local Ollama, etc.), configured per user via the Settings panel; organizations can
  enforce/lock defaults via a same-origin `config.json` (see
  [`docs/deployment.md`](docs/deployment.md)).

---

## User guide

End-user documentation — setup, a feature-by-feature walkthrough (with screenshots), a full settings
reference, and a privacy/security overview — lives in [`docs/user-guide/`](docs/user-guide/README.md).

---

## Prerequisites

- Node.js `22.11.0` (pinned in `.tool-versions`; `asdf install` if you use asdf)
- Outlook: on the web, for Windows (Microsoft 365), or for Mac
- HTTPS dev certificates (installed via `office-addin-dev-certs`)

---

## Installation & development

```bash
npm install
npx office-addin-dev-certs install   # once per machine — required by Office
npm run start                        # sideload in desktop Outlook
```

To sideload in Outlook on the web instead, follow the `office-addin-debugging` prompts from
`npm run start` or sideload `manifest.json` manually via the Outlook add-in settings.

---

## Commands

```bash
npm run test               # Vitest unit tests
npm run test:coverage      # Coverage report
npm run lint                # ESLint (office-addin-lint)
npx tsc --noEmit             # TypeScript type check
npm run build                # Production bundle to dist/
npm run validate             # Validate manifest.json
npm run stop                 # Unregister the add-in after testing
```

---

## Running in Docker

The add-in is a static bundle; `Dockerfile` builds it and serves it via
nginx (no backend, no server-side secrets):

```bash
docker build -t ai-assistant .
docker run --rm -p 8080:8080 ai-assistant
# http://localhost:8080/taskpane.html
```

See [`docs/deployment-scaleway.md`](docs/deployment-scaleway.md) for the
Docker → GHCR → Scaleway Container Registry → Scaleway Serverless
Containers pipeline (`.github/workflows/docker.yml` /
`deploy-scaleway.yml`), or [`docs/deployment.md`](docs/deployment.md) for
any generic HTTPS static host.

---

## Architecture

```
src/
├── taskpane/
│   ├── taskpane.html            Task pane HTML shell
│   ├── index.tsx                 Entry point — Office.onReady gate
│   ├── App.tsx                   Root component — FluentProvider + layout
│   ├── office-mail.ts             Office.js mailbox calls (boundary module)
│   ├── office-auth.ts             NAA/Graph auth (boundary module)
│   ├── mailbox-adapter.ts         Graph/EWS mailbox adapter selection
│   ├── ai-client.ts               OpenAI-compatible fetch wrapper (boundary module)
│   ├── agent-loop.ts              Agent loop — AI + mailbox tool calling
│   ├── triage.ts / triage-rules.ts  Rule-based triage classification + storage
│   ├── insights.ts                 Email urgency/intent classifier (untrusted-output coercion)
│   ├── use-email-insight.ts        Hook: session cache + opt-in auto-run for insights
│   ├── dashboard.ts                 Mailbox metrics aggregation (unread, needs-reply, meetings, categories)
│   ├── tasks.ts                     Follow-up task store (localStorage boundary)
│   ├── history.ts                   Conversation history store (localStorage boundary)
│   ├── policy.ts                    Same-origin config.json org-policy loader
│   ├── settings.ts                  roamingSettings read/write + AddinSettings type
│   ├── config.ts                    Build-time constants (e.g. GRAPH_CLIENT_ID)
│   ├── json-extract.ts              Shared stripCodeFence for AI JSON responses
│   ├── theme.ts / debug.ts          Fluent theme + debug logging helper
│   └── components/
│       ├── ChatPanel.tsx            Chat UI, quick actions, panel-swap orchestration
│       ├── ChatMessage.tsx / Citations.tsx   Message rendering + citation chips
│       ├── EmailInsightBanner.tsx   Urgency/intent banner + create-task entry
│       ├── DashboardPanel.tsx       Mailbox dashboard panel
│       ├── TasksPanel.tsx           Follow-up tasks list + add-from-email
│       ├── HistoryPanel.tsx         Conversation history panel
│       ├── RulesPanel.tsx / StyleProfileEditor.tsx   Triage rules + writing-style profile
│       ├── QuickActions.tsx         Summarize / draft / sort / categorize actions
│       └── SettingsPanel.tsx        Base URL / API key / model / Graph client ID form
└── commands/
    └── commands.ts                 Ribbon function commands (no task pane)
```

Office.js calls are isolated in `office-mail.ts`, `office-auth.ts`, and `mailbox-adapter.ts` —
components never import `office-js` directly, so the mailbox layer can be mocked at the boundary
in tests.

---

## Configuration

Settings are stored per-user in `Office.context.roamingSettings`:

- **Base URL** — OpenAI-compatible API endpoint (default `https://api.openai.com/v1`)
- **API key** — sent only to the configured endpoint, never logged
- **Model** — model name for `/chat/completions`
- **Graph client ID** — Entra (Azure AD) application ID for NAA/Graph mailbox access; a build-time
  default lives in `src/taskpane/config.ts` (`GRAPH_CLIENT_ID`) and can be overridden per user.
  Leave empty to fall back to EWS with limited mailbox access.
- **Auto-analyze** — opt-in, off by default; automatically classifies the open email into an
  insight banner instead of requiring a manual "Analyze" click.

---

## Deployment

See [`docs/deployment.md`](docs/deployment.md) for the full release process (production build,
HTTPS hosting, manifest/Entra redirect URIs, distribution channels, rollback), and
[`docs/deployment-scaleway.md`](docs/deployment-scaleway.md) for the containerized Scaleway path.

---

## Security

No secrets are ever hardcoded — the AI API key is user-supplied at runtime and sent only to the
configured endpoint (never logged). The only fixed identifier in source is the public Entra
multi-tenant client ID (see [ADR-001](docs/adr/ADR-001-naa-graph-replaces-ews-callback-tokens.md)).
See [`SECURITY.md`](SECURITY.md) to report a vulnerability.

---

## Contributing

See [`CONTRIBUTING.md`](CONTRIBUTING.md) for dev setup, coding standards, and the PR process, and
[`CODE_OF_CONDUCT.md`](CODE_OF_CONDUCT.md) for community expectations.

## Development conventions

Project standards, plan-first workflow, and slash commands are defined in [`CLAUDE.md`](CLAUDE.md).

## License

[MIT](LICENSE)
