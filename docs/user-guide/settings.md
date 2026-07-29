# Settings reference

Open Settings from the gear icon in the task-pane header. It opens automatically the first time if no
API key is configured. Settings are grouped into four tabs — **AI Model**, **Mailbox**, **Writing
Style**, and **Advanced** — and are stored per-user in your Outlook roaming settings, so they follow
you across the devices where you use Outlook.

Every tab shares the **Appearance** control (System / Light / Dark), which sets the task pane's colour
theme.

- [AI Model](#ai-model)
- [Mailbox](#mailbox)
- [Writing Style](#writing-style)
- [Advanced](#advanced)
- [Where settings are stored](#where-settings-are-stored)

> Your organization can pre-fill or lock some of these fields via a hosted policy file. Locked fields
> appear read-only. See [`../deployment.md`](../deployment.md) for how administrators configure this.

---

## AI Model

Connects the add-in to your AI provider.

![Settings — AI Model tab](images/settings-ai-model.png)

| Field | Description |
|-------|-------------|
| **Appearance** | Task-pane colour theme: **System**, **Light**, or **Dark**. |
| **Base URL** | The OpenAI-compatible API endpoint, e.g. `https://api.openai.com/v1`, an Azure OpenAI URL, or `http://localhost:11434/v1` for a local model. |
| **API Key** | The key for that endpoint. Stored per-user and sent **only** to the Base URL — never logged, never sent to any other server. Leave blank for endpoints that don't require a key (e.g. some local models). |
| **Model** | The model name used for `/chat/completions`. |
| **Refresh models** | Queries the endpoint for its available models to populate the dropdown. If the endpoint returns no models, an info note appears and you type the model name in manually. |
| **Auto-analyze emails** | See below. |

### Auto-analyze emails

Off by default. When on, the add-in automatically classifies **each email as you open it** into an
[insight banner](features.md#email-insights), instead of waiting for you to ask. Because this sends
the opened email's content to your configured AI endpoint every time, it is opt-in — leave it off if
you prefer AI to run only when you explicitly trigger it.

## Mailbox

Controls how the add-in accesses your mailbox (Microsoft Graph vs. EWS) and related mailbox options.
For most users the default automatic selection is correct — the add-in uses Microsoft Graph when a
[Graph client ID](#graph-client-id-optional) is available and falls back to EWS otherwise. The badge
in the pane header (e.g. **Full access**) reflects the active mode.

## Writing Style

Defines the voice the assistant uses when it drafts replies for you, so
[**Draft Reply**](features.md#drafting-a-reply) sounds like you rather than a generic bot. The profile
captures preferences such as tone, length, greeting, and sign-off. Set it once and every generated
draft follows it.

## Advanced

Identity, privacy guards, and telemetry.

![Settings — Advanced tab: Graph client ID and privacy guards](images/settings-advanced-privacy.png)

### Graph client ID (optional)

The Entra (Azure AD) application ID used for Microsoft Graph mailbox access via Nested App
Authentication. Overrides the built-in app registration; **leave empty to use the default**. With no
Graph client ID available, the add-in falls back to EWS with limited mailbox access.

### Block AI on classified emails

Off by default. When on, the add-in checks each email's **Microsoft Purview sensitivity label** (and,
when no label can be read, its content) **before sending anything to the AI endpoint**, and blocks the
send if the message looks classified/sensitive. Turning it off restores the previous, unfiltered
behavior. See [Privacy & security](privacy-and-security.md#the-classification-gate) for details.

### Redact sensitive content before sending to AI

On by default. Strips likely email addresses, phone numbers, SSNs, card numbers, and API keys/tokens
from outgoing messages **before they reach the AI endpoint**. This is deterministic, local
pattern-matching only — no AI is involved in the redaction. Turning it off restores the previous,
unredacted behavior.

### Telemetry

Optional, off-by-default operational tracing. Everything about it is described on the
[Privacy & security](privacy-and-security.md#optional-telemetry) page.

![Settings — Advanced tab: Telemetry section](images/settings-advanced-telemetry.png)

| Field | Description |
|-------|-------------|
| **Send operational telemetry** | Off by default — no data is collected or sent unless you turn this on. When enabled, only *structural* details (tool calls, LLM call duration, token counts, model name) are exported — **never** email content, prompts, or completions. |
| **Telemetry endpoint (OTLP/HTTP)** | Any OTLP-compatible backend — for example a self-hosted Langfuse instance's OTLP route. **No vendor is built in.** |
| **Telemetry token** | Sent verbatim as the `Authorization` header — e.g. `Basic <base64(publicKey:secretKey)>` for Langfuse, or `Bearer <token>` for another OTLP backend. |

Remember to click **Save** to apply changes on any tab (or **Cancel** to discard them).

## Where settings are stored

Settings live in your Outlook **roaming settings** (per-user, synced by Outlook across your devices) —
not on any server operated by the add-in. The AI API key and telemetry token are stored there and sent
only to the endpoints you configure. See [Privacy & security](privacy-and-security.md) for the full
picture of what leaves your device.
