# AI Assistant — User guide

AI Assistant is an Outlook add-in that puts an AI-powered chat assistant in a task pane next to your
mailbox. It can summarize the email you're reading, draft replies in your own writing style, suggest
folders and category labels, triage unread mail in bulk, and answer free-form questions about your
inbox — all through any OpenAI-compatible AI provider **that you configure and control**.

This guide is written for the person *using* the add-in in Outlook. If you are deploying or hosting
the add-in, see [`../deployment.md`](../deployment.md) and
[`../deployment-scaleway.md`](../deployment-scaleway.md) instead.

![The AI Assistant task pane open next to the Outlook reading pane](images/overview-chat-panel-in-outlook.png)

---

## Contents

1. **[Getting started](getting-started.md)** — install the add-in, connect an AI provider, and choose
   how it reaches your mailbox. Start here on first launch.
2. **[Features](features.md)** — a walkthrough of everything the assistant can do, with screenshots:
   contextual chat, quick actions, summaries, reply drafting, folder/tag suggestions, email insights,
   bulk triage, triage rules, and conversation history.
3. **[Settings reference](settings.md)** — every field on every Settings tab (AI Model, Mailbox,
   Writing Style, Advanced) explained.
4. **[Privacy & security](privacy-and-security.md)** — exactly what data leaves your device, where it
   goes, and the controls you have over it (classification gate, redaction, opt-in telemetry).

---

## At a glance

| I want to… | Go to |
|------------|-------|
| Install the add-in and connect it to an AI model | [Getting started](getting-started.md) |
| Summarize or reply to the email I'm reading | [Features → Quick actions](features.md#quick-actions) |
| Clean up my unread mail quickly | [Features → Bulk triage](features.md#reviewing-unread-mail-in-bulk) |
| Automate how incoming mail is sorted | [Features → Triage rules](features.md#triage-rules) |
| Change the model, endpoint, or writing style | [Settings reference](settings.md) |
| Understand what data is sent to the AI | [Privacy & security](privacy-and-security.md) |

---

## Key ideas

- **Bring your own model.** Nothing is hardcoded to a specific AI vendor. You point the add-in at any
  OpenAI-compatible `/chat/completions` endpoint — a cloud provider, a corporate gateway, or a local
  model — and supply your own API key.
- **Grounded in the open email.** The chat always knows which message you have open. Ask "summarize
  this" or "draft a reply" and it works on the current item, updating automatically as you move
  between messages.
- **Nothing leaves your device unless you ask.** Email content is sent to your configured AI endpoint
  only when you trigger an action (or when you explicitly opt in to auto-analysis). Optional guards
  can redact sensitive text or block AI entirely on classified emails. See
  [Privacy & security](privacy-and-security.md).
