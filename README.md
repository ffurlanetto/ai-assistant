# ai-assistant

AI-powered Outlook add-in (task pane) for email summarization, reply drafting, folder sorting,
and category labelling — driven by any OpenAI-compatible API.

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
- **Bring your own model** — any OpenAI-compatible `/chat/completions` endpoint (OpenAI, Azure
  OpenAI, local Ollama, etc.), configured per user via the Settings panel.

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
npx tsc --noEmit            # TypeScript type check
npm run build                # Production bundle to dist/
npm run validate             # Validate manifest.json
npm run stop                 # Unregister the add-in after testing
```

---

## Architecture

```
src/
├── taskpane/
│   ├── taskpane.html          Task pane HTML shell
│   ├── index.tsx               Entry point — Office.onReady gate
│   ├── App.tsx                 Root component — FluentProvider + layout
│   ├── office-mail.ts           Office.js mailbox calls (boundary module)
│   ├── office-auth.ts           NAA/Graph auth (boundary module)
│   ├── mailbox-adapter.ts       Graph/EWS mailbox adapter selection
│   ├── ai-client.ts             OpenAI-compatible fetch wrapper (boundary module)
│   ├── agent-loop.ts            Agent loop — AI + mailbox tool calling
│   ├── settings.ts              roamingSettings read/write + AddinSettings type
│   ├── config.ts                Build-time constants (e.g. GRAPH_CLIENT_ID)
│   ├── debug.ts                 Debug logging helper
│   └── components/
│       ├── ChatPanel.tsx        Chat UI + quick actions
│       ├── ChatMessage.tsx      Single chat message rendering
│       ├── QuickActions.tsx     Summarize / draft / sort / categorize actions
│       └── SettingsPanel.tsx    Base URL / API key / model / Graph client ID form
└── commands/
    └── commands.ts             Ribbon function commands (no task pane)
```

Office.js calls are isolated in `office-mail.ts` and `office-auth.ts` — components never import
`office-js` directly, so the mailbox layer can be mocked at the boundary in tests.

---

## Configuration

Settings are stored per-user in `Office.context.roamingSettings`:

- **Base URL** — OpenAI-compatible API endpoint (default `https://api.openai.com/v1`)
- **API key** — sent only to the configured endpoint, never logged
- **Model** — model name for `/chat/completions`
- **Graph client ID** — Entra (Azure AD) application ID for NAA/Graph mailbox access; a build-time
  default lives in `src/taskpane/config.ts` (`GRAPH_CLIENT_ID`) and can be overridden per user.
  Leave empty to fall back to EWS with limited mailbox access.

---

## Deployment

See [`docs/deployment.md`](docs/deployment.md) for the full release process (production build,
HTTPS hosting, manifest/Entra redirect URIs, distribution channels, rollback).

---

## Development conventions

Project standards, plan-first workflow, and slash commands are defined in [`CLAUDE.md`](CLAUDE.md).
