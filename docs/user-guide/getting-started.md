# Getting started

This page takes you from a fresh Outlook to a working assistant: install the add-in, connect an AI
provider, and choose how it reaches your mailbox.

- [1. Requirements](#1-requirements)
- [2. Install the add-in](#2-install-the-add-in)
- [3. Open the task pane](#3-open-the-task-pane)
- [4. Connect an AI provider](#4-connect-an-ai-provider)
- [5. Choose how the add-in reaches your mailbox](#5-choose-how-the-add-in-reaches-your-mailbox)
- [6. Send your first message](#6-send-your-first-message)

---

## 1. Requirements

- **Outlook** — one of:
  - Outlook on the web (Edge or Chrome)
  - Outlook for Windows (Microsoft 365)
  - Outlook for Mac
- **An AI endpoint** — the base URL and API key of any OpenAI-compatible service (for example OpenAI,
  Azure OpenAI, a corporate AI gateway, or a locally hosted model such as Ollama). You provide these
  in Settings; the add-in ships with **no** built-in provider or key.
- The add-in must be **hosted over HTTPS** (Office refuses to load add-ins over plain HTTP). If your
  organization has already published AI Assistant, you'll receive its manifest or find it in your
  organization's add-in catalog.

## 2. Install the add-in

How you install depends on how the add-in was distributed to you:

- **From your organization's catalog** — In Outlook, open **Get Add-ins / All Apps → Admin-managed**
  (or **My organization**) and add **AI Assistant**.
- **From a manifest file** — In Outlook, open **Get Add-ins → My add-ins → Add a custom add-in →
  Add from file** and select the provided `manifest.json`.

Once installed, AI Assistant appears as a button on the Outlook ribbon (in the reading and compose
surfaces).

> If you are a developer sideloading the add-in locally, follow the build/sideload steps in the
> project [`README.md`](../../README.md) and [`../deployment.md`](../deployment.md) instead.

## 3. Open the task pane

Select a message in your inbox, then click **AI Assistant** on the ribbon. The task pane opens on the
right, alongside the message you have open.

![The AI Assistant task pane docked beside the Outlook reading pane](images/overview-chat-panel-in-outlook.png)

The header shows the assistant name, an approximate **token counter** for the current conversation, a
mailbox-access badge (e.g. **Full access**), and a row of icons for the Dashboard, Tasks, History,
Rules, and Settings panels.

## 4. Connect an AI provider

The first time you open the pane, the **Settings** panel opens automatically if no API key is
configured. Otherwise, open it yourself with the gear icon in the header.

On the **AI Model** tab, fill in:

![Settings — AI Model tab](images/settings-ai-model.png)

| Field | What to enter |
|-------|---------------|
| **Base URL** | Your provider's OpenAI-compatible endpoint, e.g. `https://api.openai.com/v1`, an Azure OpenAI URL, or `http://localhost:11434/v1` for a local model. |
| **API Key** | The key for that endpoint. It is stored per-user and sent **only** to the URL above — never logged, never sent anywhere else. |
| **Model** | The model name to call. Use **Refresh models** to pull the list from the endpoint; if the endpoint doesn't advertise its models, type the name in manually (e.g. `gpt-oss:120b-cloud`). |

Optionally set **Appearance** (System / Light / Dark) and **Auto-analyze emails** (off by default —
see [Settings reference](settings.md#auto-analyze-emails)). Click **Save**.

## 5. Choose how the add-in reaches your mailbox

The add-in reads your mailbox in one of two ways, shown by the badge in the header:

- **Microsoft Graph (full access)** — used when a **Graph client ID** is configured. This gives the
  assistant full mailbox access (search and read across folders, move messages, apply categories) via
  Nested App Authentication. A default client ID may already be built in; you can override it on the
  **Advanced** tab (see [Settings reference](settings.md#graph-client-id-optional)).
- **EWS fallback (limited)** — used when no Graph client ID is available. The assistant can work with
  the currently open item but has limited cross-folder capability.

For everyday use you don't have to configure anything here — the add-in picks the best available mode
automatically.

## 6. Send your first message

Type into **Ask anything about your emails…** at the bottom of the pane and press **Send**, or use one
of the [Quick actions](features.md#quick-actions) above the input box. Try:

- *"Summarize the current email in concise bullet points."*
- *"Draft a polite reply saying I'll respond by Friday."*
- *"Review all unread emails and suggest tags and folders."*

That's it — you're set up. Continue to the **[Features](features.md)** walkthrough to see everything
the assistant can do.
