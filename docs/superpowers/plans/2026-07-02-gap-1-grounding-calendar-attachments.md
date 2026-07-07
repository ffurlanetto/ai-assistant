# Plan — Gap #1: broaden grounding (calendar + attachments)

> Goal: give the assistant **targeted** access beyond the email body — calendar
> events and the content of the current email's attachments. Grounding is deliberately
> **narrow**: no OneDrive/SharePoint/Teams/People (YAGNI), only calendar + attachments.
>
> Level: feature plan (breakdown + interfaces + key code). Some parsing steps depend on the
> actual Graph/Office.js format and will be finalized during implementation.

## Approach

Two new sources, exposed as agent **tools** (like `list_emails`):
1. **Calendar** — read-only via Graph `GET /me/calendarView`. New scope `Calendars.Read`.
2. **Attachments** — of the current email, via Office.js (`item.attachments` + `getAttachmentContentAsync`)
   to stay within the existing `Mail.Read` scope and also work over EWS/on-prem.

`OfficeJsAdapter` and `GraphAdapter` gain methods; the agent gains tools.

## Decisions

- **Attachment extraction**: v1 = **text/PDF** attachments (extractable text) only; images/binary
  → return name + type, no content. (OCR is out of scope.)
  - **Implemented scope (signed off 2026-07-02):** v1 extracts **plain-text formats only**
    (`.txt/.md/.json/.csv/.log`). **PDF text extraction is deferred** — PDFs return metadata
    (name + type) with no text, same as images/binary, because real PDF parsing requires a new
    pinned dependency. Accepted as a v1 scope reduction; PDF text extraction is a separate follow-up.
- **Calendar**: read-only (no event creation in v1).

## Files

- `src/taskpane/office-auth.ts` — add `Calendars.Read` to `GRAPH_SCOPES`.
- `src/taskpane/mailbox-adapter.ts` — `MailboxAdapter.listCalendarEvents(...)`, Graph + EWS impl (EWS: degrade cleanly if unsupported).
- `src/taskpane/office-mail.ts` — `listAttachments()`, `readAttachmentText(id)`.
- `src/taskpane/agent-loop.ts` — tools `list_calendar_events`, `list_attachments`, `read_attachment`.
- Associated tests.

---

### Task 1 — Scope + calendar tool (Graph)

- [ ] Add `"Calendars.Read"` to `GRAPH_SCOPES` (`office-auth.ts`). Test: `IsNaaSupported`/scopes unchanged; mock updated.
- [ ] `MailboxAdapter`: add `listCalendarEvents(fromIso: string, toIso: string): Promise<CalendarEvent[]>` (interface `CalendarEvent { id; subject; start; end; organizer; location }`).
- [ ] `GraphAdapter.listCalendarEvents` → `GET /me/calendarView?startDateTime=..&endDateTime=..&$select=subject,start,end,organizer,location&$orderby=start/dateTime&$top=50`. Test with mocked `fetch` (assert URL + parsing).
- [ ] `OfficeJsAdapter.listCalendarEvents` → EWS not covered in v1: throw a clear message "Calendar requires Graph (Exchange Online)". Test the message.
- [ ] `UnavailableMailboxAdapter.listCalendarEvents` → same "connect account" message.
- [ ] Agent tool `list_calendar_events` (params `date_from`, `date_to`) in `agent-loop.ts` + `executeTool`. Test: call → `adapter.listCalendarEvents`.
- [ ] tsc + lint + tests green. Commit `feat: calendar grounding via Graph calendarView`.

### Task 2 — Current email attachments (Office.js)

- [ ] `office-mail.ts`: `listAttachments(): Promise<AttachmentMeta[]>` (`{ id, name, contentType, size, isInline }`) from `Office.context.mailbox.item.attachments`.
- [ ] `office-mail.ts`: `readAttachmentText(id): Promise<string>` via `item.getAttachmentContentAsync`; decode based on `format`; for non-text types, return `""` + metadata (the body of the text/PDF extraction logic is finalized during implementation — start with text/plain, JSON, .md).
- [ ] Agent tools `list_attachments` (no params) and `read_attachment` (`attachment_id`) in `agent-loop.ts`. The system prompt mentions their use for reasoning about the current email's attachments.
- [ ] Mock Office `item.attachments` / `getAttachmentContentAsync` in `tests/vitest.setup.ts`. Tests: listing + reading a text attachment.
- [ ] tsc + lint + tests green. Commit `feat: read current-email attachments as agent tools`.

## Out of scope (YAGNI)

OneDrive/SharePoint/Files, Teams, People/Contacts, image OCR, event creation, semantic RAG
(see gap #3 for citations; a separate gap possible for indexing).

## Order

Task 1 (calendar) → Task 2 (attachments). Independent; can be parallelized.
