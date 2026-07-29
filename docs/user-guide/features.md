# Features

A tour of everything AI Assistant can do, with screenshots. Each section is independent — jump to
whatever you need.

- [The chat panel](#the-chat-panel)
- [Quick actions](#quick-actions)
- [Summarizing the current email](#summarizing-the-current-email)
- [Drafting a reply](#drafting-a-reply)
- [Suggesting folders and tags](#suggesting-folders-and-tags)
- [Email insights](#email-insights)
- [Reviewing unread mail in bulk](#reviewing-unread-mail-in-bulk)
- [Triage rules](#triage-rules)
- [Conversation history](#conversation-history)
- [Dashboard and follow-up tasks](#dashboard-and-follow-up-tasks)

---

## The chat panel

The chat panel is the main surface. It always knows which email you have open in Outlook and keeps the
conversation grounded in that message — as you click between messages, the assistant follows along.

![The chat panel answering a request about unread emails](images/overview-chat-panel-in-outlook.png)

Ask anything in natural language — *"what does this email want from me?"*, *"list the action items"*,
*"who is waiting on a reply?"* — and the assistant answers using the open message and, when it has
mailbox access, other messages it looks up on your behalf. When it reads other emails to answer you,
it lists them as **Sources** beneath its reply so you can see what it based the answer on.

Responses are rendered as rich text (headings, bullet lists, tables), and answers that produce text
you might want to reuse offer an **Insert into email** action to drop the result into a reply or new
message.

## Quick actions

Above the message box is a row of one-tap actions for the most common tasks. Each runs against the
email you currently have open.

![The Summarize, Draft Reply, Suggest Folder, and Suggest Tags quick actions above the input box](images/quick-actions-and-chat-input.png)

| Action | What it does |
|--------|--------------|
| **Summarize** | Condenses the current email into concise bullet points. |
| **Draft Reply** | Writes a reply in your configured writing style, ready to review and insert. |
| **Suggest Folder** | Proposes a destination folder to move the message to (Graph access required). |
| **Suggest Tags** | Proposes Outlook categories to apply to the message (Graph access required). |

You can always achieve the same things by typing a request into **Ask anything about your emails…** —
the quick actions are just shortcuts.

## Summarizing the current email

Click **Summarize** (or ask for a summary) and the assistant returns a structured breakdown of the
open message — sender, subject, key content points, and any action required.

![A bullet-point summary of the open email](images/summarize-current-email.png)

This is the fastest way to triage a long or dense message without reading all of it.

## Drafting a reply

**Draft Reply** generates a response written in *your* voice. The tone, length, greeting, and sign-off
come from your **Writing Style** profile (see [Settings reference](settings.md#writing-style)), so the
drafts sound like you rather than a generic assistant. Review the draft, tweak it, and use **Insert
into email** to place it into your reply.

You can also refine an existing draft — open a message you're composing and ask *"suggest ways to
improve this draft's tone and clarity."*

## Suggesting folders and tags

When the add-in has Microsoft Graph access, it can help you organize mail:

- **Suggest Folder** proposes where to move the current message and lets you apply the move.
- **Suggest Tags** proposes Outlook categories (the coloured labels you can filter by) and applies the
  ones you accept.

Both present suggestions for you to confirm — nothing is moved or labelled without your approval.

## Email insights

For the open email, the assistant can show an **insight banner**: an urgency level, a suggested action
category, and the concrete asks the email is making of you.

![An email insight banner showing urgency, a suggested action, and the asks](images/email-insight-banner.png)

In the example above, the message is classified as **normal** urgency with a suggested **Schedule**
action and a single ask — *review document*. From the banner you can act on the suggestion or turn the
email into a [follow-up task](#dashboard-and-follow-up-tasks).

Insights run on demand by default. You can turn on **Auto-analyze emails** to have the banner appear
automatically whenever you open a message — see [Settings reference](settings.md#auto-analyze-emails).
Because auto-analysis sends each opened email to the AI endpoint, it is off by default.

## Reviewing unread mail in bulk

Ask the assistant to review your unread mail — *"review all unread emails and suggest tags and
folders"* or *"analyze all unread emails, identify emails I can delete"* — and it produces an audit of
every unread message with a suggested label and destination folder for each.

The results come with checkboxes so you can act on many messages at once. Select the ones you want,
then use the bulk action bar to **Move to…** a folder, **Apply tags…**, or **Delete** them.

![Bulk-selecting unread emails with the Move to / Apply tags / Delete action bar](images/bulk-triage-select-move-tag-delete.png)

This turns an inbox cleanup that would take dozens of clicks into a few selections. Destructive
actions still require your explicit selection and confirmation.

## Triage rules

Triage rules let you define, in plain language, how mail should be classified and acted on — so
sorting happens consistently without asking the assistant each time.

![The Triage rules panel with existing rules and the New rule form](images/triage-rules-editor.png)

Each rule has:

- **Name** — a label for the rule (e.g. *Google security alerts*).
- **When** — a natural-language condition (e.g. *"Email is from `no-reply@accounts.google.com` AND
  subject contains 'Alerte de sécurité'"*, or *"Email is a promotional or marketing email…"*).
- **Move to folder** *(optional)* — a destination folder for matching mail.
- **Categories** *(optional, comma-separated)* — Outlook categories to apply.

Add, edit (pencil icon), or delete (trash icon) rules from this panel, then run a triage pass over
your mailbox. As with the other actions, moves and category changes are applied with a
confirm-before-apply flow.

## Conversation history

Every chat is saved locally on your device so you can pick up where you left off. Open the History
panel to browse past conversations, resume one, start a **New conversation**, or delete entries.

![The Conversations panel with New conversation, Export history, and a list of past chats](images/conversation-history-and-export.png)

- **New conversation** starts a fresh chat grounded in the currently open email.
- **Export history** downloads a JSON file of your conversation history stored on this device. As the
  panel notes, **no email content is included** in the export — only your side of the conversations.
- The trash icon on each row deletes that conversation.

History is stored on the device only; it is not uploaded anywhere.

## Dashboard and follow-up tasks

Two more panels round out the assistant (reachable from the header icons):

- **Dashboard** — a mailbox overview: unread count, a needs-reply queue, today's meetings, and a
  breakdown of your categories, plus an on-demand AI "summarize my day" digest.
- **Tasks** — a list of follow-up tasks. Turn any email into a tracked task (with an optional due
  date) from the insight banner or the Tasks panel, then check items off as you complete them. Tasks
  are stored locally on your device.
