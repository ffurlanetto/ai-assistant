# Privacy & security

This page explains, in plain language, exactly what data AI Assistant sends, where it goes, and the
controls you have over it. The short version: **nothing leaves your device unless you ask it to**, the
only external service that ever receives email content is the AI endpoint *you* configure, and several
guards let you tighten that further.

- [What gets sent, and when](#what-gets-sent-and-when)
- [Where things are stored](#where-things-are-stored)
- [The classification gate](#the-classification-gate)
- [Redaction](#redaction)
- [Optional telemetry](#optional-telemetry)
- [What is never done](#what-is-never-done)

---

## What gets sent, and when

Email content is sent to your **configured AI endpoint** only when you trigger an action that needs
it:

- Using a [quick action](features.md#quick-actions) (Summarize, Draft Reply, Suggest Folder, Suggest
  Tags).
- Sending a chat message that requires reading mail.
- Running a [bulk review](features.md#reviewing-unread-mail-in-bulk) or
  [triage](features.md#triage-rules).
- **Automatically**, for each opened email, **only if** you have turned on
  [Auto-analyze emails](settings.md#auto-analyze-emails) (off by default).

The content goes to exactly one place: the **Base URL** you set on the
[AI Model tab](settings.md#ai-model). There is no intermediary server and no built-in provider — you
choose the endpoint (a cloud API, a corporate gateway, or a local model) and supply your own key.

## Where things are stored

| Data | Location |
|------|----------|
| AI Base URL, API key, model, writing style, and other settings | Your Outlook **roaming settings** (per-user), synced by Outlook across your devices — not on any add-in server. |
| Conversation history | **Locally on your device.** Not uploaded. Exporting it produces a JSON file that **excludes email content** — see [Conversation history](features.md#conversation-history). |
| Follow-up tasks | Locally on your device. |

The AI API key and the telemetry token are stored in roaming settings and sent **only** to the
endpoints you configure — they are never logged.

## The classification gate

**Setting:** [Advanced → Block AI on classified emails](settings.md#block-ai-on-classified-emails)
(off by default).

When enabled, the add-in inspects each email's **Microsoft Purview sensitivity label** — and, when no
label can be read, its content — *before* sending anything to the AI endpoint, and blocks the send for
messages that look classified or sensitive. Use this if your organization handles labelled/regulated
mail and you want a hard stop on AI egress for those items. Turning it off restores the previous,
unfiltered behavior.

## Redaction

**Setting:** [Advanced → Redact sensitive content before sending to AI](settings.md#redact-sensitive-content-before-sending-to-ai)
(on by default).

Before any message reaches the AI endpoint, the add-in strips patterns that commonly carry sensitive
data — email addresses, phone numbers, SSNs, card numbers, and API keys/tokens. This is **deterministic,
local pattern-matching only**: no AI is involved in deciding what to redact, and the redaction happens
on your device before the request goes out. Leave it on unless you have a specific reason to send raw
content.

## Optional telemetry

**Setting:** [Advanced → Telemetry](settings.md#telemetry) (off by default).

Telemetry is entirely opt-in and there is **no built-in vendor**. When you turn it on and point it at
an OTLP-compatible endpoint of your choosing (for example a self-hosted Langfuse instance), the add-in
exports **only structural operational data** to help you understand performance and errors:

- tool calls made
- LLM call duration
- token counts
- model name

It **never** exports email content, your prompts, or the AI's completions. The telemetry token you
provide is sent verbatim as the `Authorization` header to that endpoint and nowhere else.

## What is never done

- No email content, prompt, or AI completion is ever sent to any server other than the AI endpoint you
  configure.
- No secrets or API keys are hardcoded in the add-in — the AI key and telemetry token are yours,
  supplied at runtime.
- No data is collected by default: telemetry is off, auto-analysis is off, and the classification gate
  and redaction default to the safer setting.
- API keys and tokens are never written to logs.

---

For the architectural decisions behind the classification gate and telemetry, see
[ADR-005](../adr/ADR-005-ai-egress-sensitivity-classification.md) and
[ADR-006](../adr/ADR-006-opt-in-otlp-telemetry.md). To report a security issue, see
[`SECURITY.md`](../../SECURITY.md).
