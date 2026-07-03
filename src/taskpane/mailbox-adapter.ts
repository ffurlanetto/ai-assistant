import type { AddinSettings } from "./settings";
import {
  getGraphTokenSilent,
  getGraphTokenInteractive,
  ensureGraphToken,
  isNaaSupported,
  FEATURE_SCOPES,
  GraphConsentRequiredError,
} from "./office-auth";
import { GRAPH_CLIENT_ID } from "./config";
import { debugLog } from "./debug";

// User-facing message when mailbox-wide access needs an account connection.
const CONNECT_ACCOUNT_MESSAGE =
  "Connect your account to search your mailbox. " +
  "Summarizing, drafting, and replying to the currently open email still work.";

// Shared by every adapter: compose/reply always goes through Office.js
// (ADR-001), regardless of whether the adapter reads mail via EWS or Graph.
// Centralizing here means the `<br>` line-break conversion is fixed in one
// place instead of drifting across OfficeJsAdapter / GraphAdapter /
// UnavailableMailboxAdapter.
export function openComposeWindow(to: string, subject: string, body: string): void {
  Office.context.mailbox.displayNewMessageForm({
    toRecipients: [to],
    subject,
    htmlBody: `<p>${body.replace(/\n/g, "<br>")}</p>`,
  });
}

export function openReplyWindow(body: string): void {
  const item = Office.context.mailbox.item;
  if (!item) throw new Error("No active mail item");
  item.displayReplyForm({ htmlBody: `<p>${body.replace(/\n/g, "<br>")}</p>` });
}

export interface EmailSummary {
  id: string;
  subject: string;
  from: string;
  receivedAt: string;
  isRead: boolean;
  preview: string;
}

export interface SearchOptions {
  query?: string;
  dateFrom?: string;
  dateTo?: string;
  from?: string;
}

export type ListFilter = "today" | "unread" | "needs_reply";

export interface CalendarEvent {
  id: string;
  subject: string;
  start: string;
  end: string;
  organizer: string;
  location: string;
}

export interface MailFolder {
  id: string;
  displayName: string;
}

export interface MailboxAdapter {
  readonly type: "graph" | "officejs" | "unavailable";
  listEmails(filter: ListFilter, folder?: string): Promise<EmailSummary[]>;
  searchEmails(options: SearchOptions): Promise<EmailSummary[]>;
  getEmailBody(itemId: string): Promise<string>;
  draftNewEmail(to: string, subject: string, body: string): Promise<void>;
  replyToEmail(itemId: string, body: string): Promise<void>;
  listCalendarEvents(fromIso: string, toIso: string): Promise<CalendarEvent[]>;
  listFolders(): Promise<MailFolder[]>;
  moveEmail(itemId: string, folderId: string): Promise<void>;
  applyCategories(itemId: string, categories: string[]): Promise<void>;
  createFolder(name: string, parentFolderId?: string): Promise<MailFolder>;
  deleteFolder(folderId: string): Promise<void>;
  deleteEmail(messageId: string): Promise<void>;
}

// Read-only calendar grounding requires Graph (Exchange Online). EWS on-premises
// mailboxes have no calendarView-equivalent wired up in v1 — degrade cleanly
// with a clear, actionable message rather than a confusing protocol error.
const CALENDAR_REQUIRES_GRAPH_MESSAGE = "Calendar requires Graph (Exchange Online).";

// Listing folders and moving messages between them are Graph-only in v1 (see
// plan gap-4) — EWS move/folder-listing is not implemented.
const FOLDERS_REQUIRE_GRAPH_MESSAGE = "Listing folders requires Graph (Exchange Online).";
const MOVE_REQUIRES_GRAPH_MESSAGE = "Moving email requires Graph (Exchange Online).";

// Creating/deleting folders and deleting messages are also Graph-only in v1 —
// EWS has no equivalent wired up, so degrade with the same clear message
// pattern rather than a confusing protocol error.
const CREATE_FOLDER_REQUIRES_GRAPH_MESSAGE = "Creating folders requires Graph (Exchange Online).";
const DELETE_FOLDER_REQUIRES_GRAPH_MESSAGE = "Deleting folders requires Graph (Exchange Online).";
const DELETE_EMAIL_REQUIRES_GRAPH_MESSAGE = "Deleting email requires Graph (Exchange Online).";

// Office.js can only apply categories to the currently open mail item — it has
// no API to write categories on an arbitrary message by ID.
const APPLY_CATEGORIES_CURRENT_ITEM_ONLY_MESSAGE =
  "Applying categories without Graph is only supported for the currently open email.";

/**
 * Applies categories via Office.js `item.categories.addAsync`, which only
 * operates on the currently open mail item. Shared by `OfficeJsAdapter` and
 * `UnavailableMailboxAdapter` since neither has Graph write access.
 */
function applyCategoriesToCurrentItem(itemId: string, categories: string[]): Promise<void> {
  const item = Office.context.mailbox.item;
  if (!item) throw new Error("No active mail item");
  const currentItemId = (item as { itemId?: string }).itemId;
  if (currentItemId && currentItemId !== itemId) {
    throw new Error(APPLY_CATEGORIES_CURRENT_ITEM_ONLY_MESSAGE);
  }
  return new Promise((resolve, reject) => {
    item.categories.addAsync(categories, (result: Office.AsyncResult<void>) => {
      if (result.status === Office.AsyncResultStatus.Failed) {
        reject(new Error(`Failed to apply categories: ${result.error?.message ?? "unknown"}`));
        return;
      }
      resolve();
    });
  });
}

// ─── EWS helpers ────────────────────────────────────────────────────────────

const EWS_NS = {
  SOAP: "http://schemas.xmlsoap.org/soap/envelope/",
  T: "http://schemas.microsoft.com/exchange/services/2006/types",
  M: "http://schemas.microsoft.com/exchange/services/2006/messages",
};

function isIsoDate(value: string | undefined): value is string {
  return !!value && /^\d{4}-\d{2}-\d{2}$/.test(value);
}

// OData string literals: escape ' by doubling it, per OData V4 spec.
function escapeODataLiteral(value: string): string {
  return value.replace(/'/g, "''");
}

// OData $search phrase: also strip " since it terminates the quoted phrase.
function escapeODataQuoted(value: string): string {
  return escapeODataLiteral(value).replace(/"/g, "");
}

function xmlEscape(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function ewsEnvelope(bodyContent: string): string {
  return `<?xml version="1.0" encoding="utf-8"?>
<soap:Envelope xmlns:soap="${EWS_NS.SOAP}" xmlns:t="${EWS_NS.T}" xmlns:m="${EWS_NS.M}">
    <soap:Header><t:RequestServerVersion Version="Exchange2013"/></soap:Header>
    <soap:Body>${bodyContent}</soap:Body>
</soap:Envelope>`;
}

function tag(el: Document | Element, localName: string): Element | undefined {
  return el.getElementsByTagNameNS(EWS_NS.T, localName)[0];
}

function parseEwsItems(doc: Document): EmailSummary[] {
  const msgs = doc.getElementsByTagNameNS(EWS_NS.T, "Message");
  const results: EmailSummary[] = [];
  for (let i = 0; i < msgs.length; i++) {
    const msg = msgs[i];
    const id = tag(msg, "ItemId")?.getAttribute("Id") ?? "";
    if (!id) continue;
    const subject = tag(msg, "Subject")?.textContent ?? "(no subject)";
    const from = tag(msg, "EmailAddress")?.textContent ?? "";
    const receivedAt = tag(msg, "DateTimeReceived")?.textContent ?? "";
    const isRead = tag(msg, "IsRead")?.textContent?.toLowerCase() === "true";
    const bodyText = tag(msg, "Body")?.textContent ?? "";
    results.push({ id, subject, from, receivedAt, isRead, preview: bodyText.slice(0, 200) });
  }
  return results;
}

// ─── OfficeJsAdapter ─────────────────────────────────────────────────────────

export class OfficeJsAdapter implements MailboxAdapter {
  readonly type = "officejs" as const;

  private makeEwsRequest(xml: string): Promise<Document> {
    // Log size only — the SOAP request/response bodies contain email subjects,
    // addresses, and message content (PII); never emit them, even opt-in.
    debugLog("ews:request", { bytes: xml.length });
    return new Promise((resolve, reject) => {
      Office.context.mailbox.makeEwsRequestAsync(xml, (result: Office.AsyncResult<string>) => {
        if (result.status === Office.AsyncResultStatus.Failed) {
          debugLog("ews:failed", { code: result.error?.code });
          reject(new Error(result.error?.message ?? "EWS request failed"));
          return;
        }
        debugLog("ews:response", { bytes: result.value?.length ?? 0 });
        resolve(new DOMParser().parseFromString(result.value, "text/xml"));
      });
    });
  }

  private findItemXml(restriction: string, queryString?: string): string {
    const restrictionBlock = queryString
      ? `<m:QueryString>${queryString}</m:QueryString>`
      : restriction
        ? `<m:Restriction>${restriction}</m:Restriction>`
        : "";
    return ewsEnvelope(`
        <m:FindItem Traversal="Shallow">
            <m:ItemShape>
                <t:BaseShape>IdOnly</t:BaseShape>
                <t:AdditionalProperties>
                    <t:FieldURI FieldURI="item:Subject"/>
                    <t:FieldURI FieldURI="message:From"/>
                    <t:FieldURI FieldURI="item:DateTimeReceived"/>
                    <t:FieldURI FieldURI="message:IsRead"/>
                    <t:FieldURI FieldURI="item:Body"/>
                </t:AdditionalProperties>
                <t:BodyType>Text</t:BodyType>
            </m:ItemShape>
            <m:IndexedPageItemView MaxEntriesReturned="50" Offset="0" BasePoint="Beginning"/>
            ${restrictionBlock}
            <m:SortOrder>
                <t:FieldOrder Order="Descending">
                    <t:FieldURI FieldURI="item:DateTimeReceived"/>
                </t:FieldOrder>
            </m:SortOrder>
            <m:ParentFolderIds>
                <t:DistinguishedFolderId Id="inbox"/>
            </m:ParentFolderIds>
        </m:FindItem>`);
  }

  async listEmails(filter: ListFilter): Promise<EmailSummary[]> {
    const today = new Date().toISOString().split("T")[0];
    const sevenDaysAgo = new Date(Date.now() - 7 * 24 * 60 * 60 * 1000).toISOString().split("T")[0];

    let restriction = "";
    if (filter === "today") {
      restriction = `
            <t:IsGreaterThanOrEqualTo>
                <t:FieldURI FieldURI="item:DateTimeReceived"/>
                <t:FieldURIOrConstant><t:Constant Value="${today}T00:00:00Z"/></t:FieldURIOrConstant>
            </t:IsGreaterThanOrEqualTo>`;
    } else if (filter === "unread" || filter === "needs_reply") {
      const dateFilter = `
            <t:IsGreaterThanOrEqualTo>
                <t:FieldURI FieldURI="item:DateTimeReceived"/>
                <t:FieldURIOrConstant><t:Constant Value="${sevenDaysAgo}T00:00:00Z"/></t:FieldURIOrConstant>
            </t:IsGreaterThanOrEqualTo>`;
      const unreadFilter = `
            <t:IsEqualTo>
                <t:FieldURI FieldURI="message:IsRead"/>
                <t:FieldURIOrConstant><t:Constant Value="false"/></t:FieldURIOrConstant>
            </t:IsEqualTo>`;
      restriction = `<t:And>${dateFilter}${unreadFilter}</t:And>`;
    }

    const doc = await this.makeEwsRequest(this.findItemXml(restriction));
    return parseEwsItems(doc);
  }

  async searchEmails(options: SearchOptions): Promise<EmailSummary[]> {
    const queryParts: string[] = [];
    if (options.query) queryParts.push(options.query);
    if (options.from) queryParts.push(`from:${options.from}`);

    const dateFrom = isIsoDate(options.dateFrom) ? options.dateFrom : undefined;
    const dateTo = isIsoDate(options.dateTo) ? options.dateTo : undefined;

    const dateRestriction =
      dateFrom || dateTo
        ? `
            <t:And>
                ${
                  dateFrom
                    ? `<t:IsGreaterThanOrEqualTo>
                    <t:FieldURI FieldURI="item:DateTimeReceived"/>
                    <t:FieldURIOrConstant><t:Constant Value="${dateFrom}T00:00:00Z"/></t:FieldURIOrConstant>
                </t:IsGreaterThanOrEqualTo>`
                    : ""
                }
                ${
                  dateTo
                    ? `<t:IsLessThanOrEqualTo>
                    <t:FieldURI FieldURI="item:DateTimeReceived"/>
                    <t:FieldURIOrConstant><t:Constant Value="${dateTo}T23:59:59Z"/></t:FieldURIOrConstant>
                </t:IsLessThanOrEqualTo>`
                    : ""
                }
            </t:And>`
        : "";

    const queryString = queryParts.length > 0 ? xmlEscape(queryParts.join(" ")) : undefined;
    const doc = await this.makeEwsRequest(this.findItemXml(dateRestriction, queryString));
    return parseEwsItems(doc);
  }

  async getEmailBody(itemId: string): Promise<string> {
    const xml = ewsEnvelope(`
            <m:GetItem>
                <m:ItemShape>
                    <t:BaseShape>IdOnly</t:BaseShape>
                    <t:AdditionalProperties>
                        <t:FieldURI FieldURI="item:Body"/>
                    </t:AdditionalProperties>
                    <t:BodyType>Text</t:BodyType>
                </m:ItemShape>
                <m:ItemIds>
                    <t:ItemId Id="${xmlEscape(itemId)}"/>
                </m:ItemIds>
            </m:GetItem>`);
    const doc = await this.makeEwsRequest(xml);
    return tag(doc, "Body")?.textContent ?? "";
  }

  async draftNewEmail(to: string, subject: string, body: string): Promise<void> {
    openComposeWindow(to, subject, body);
  }

  async replyToEmail(_itemId: string, body: string): Promise<void> {
    // displayReplyForm is on the current item, not on Mailbox — Office.js reply
    // always targets the currently selected item. _itemId is accepted for
    // interface consistency with GraphAdapter.
    openReplyWindow(body);
  }

  async listCalendarEvents(): Promise<CalendarEvent[]> {
    // EWS has a FindItem/CalendarView equivalent, but it is not implemented in
    // v1 (see plan gap-1) — degrade cleanly instead of a confusing protocol error.
    throw new Error(CALENDAR_REQUIRES_GRAPH_MESSAGE);
  }

  async listFolders(): Promise<MailFolder[]> {
    throw new Error(FOLDERS_REQUIRE_GRAPH_MESSAGE);
  }

  async moveEmail(): Promise<void> {
    throw new Error(MOVE_REQUIRES_GRAPH_MESSAGE);
  }

  async applyCategories(itemId: string, categories: string[]): Promise<void> {
    return applyCategoriesToCurrentItem(itemId, categories);
  }

  async createFolder(): Promise<MailFolder> {
    throw new Error(CREATE_FOLDER_REQUIRES_GRAPH_MESSAGE);
  }

  async deleteFolder(): Promise<void> {
    throw new Error(DELETE_FOLDER_REQUIRES_GRAPH_MESSAGE);
  }

  async deleteEmail(): Promise<void> {
    throw new Error(DELETE_EMAIL_REQUIRES_GRAPH_MESSAGE);
  }
}

// ─── GraphAdapter ─────────────────────────────────────────────────────────────

const GRAPH_BASE = "https://graph.microsoft.com/v1.0";
const GRAPH_FIELDS = "$select=id,subject,from,receivedDateTime,isRead,body";

interface GraphMessage {
  id: string;
  subject: string;
  from: { emailAddress: { name: string; address: string } };
  receivedDateTime: string;
  isRead: boolean;
  body: { contentType: string; content: string };
}

interface GraphCalendarEvent {
  id: string;
  subject: string;
  start: { dateTime: string; timeZone: string };
  end: { dateTime: string; timeZone: string };
  organizer: { emailAddress: { name: string; address: string } };
  location: { displayName: string };
}

// Shown when an elevated operation (write, calendar) can't get its scope
// silently — the baseline connect token doesn't cover it, and the account
// hasn't consented to the wider scope yet. Actionable, and doesn't leak MSAL
// internals to the user.
const NEEDS_ELEVATION_MESSAGE =
  "This action needs additional mailbox permission. Reconnect to grant it.";

export class GraphAdapter implements MailboxAdapter {
  readonly type = "graph" as const;

  // `token` is the baseline bearer header (`Bearer <access token>`) used for
  // all read operations. `clientId` is retained so elevated operations can
  // acquire their own scope lazily via `ensureGraphToken` — the connect-time
  // token only ever carries `BASELINE_SCOPES` (incremental consent).
  constructor(
    private readonly token: string,
    private readonly clientId: string
  ) {}

  /**
   * Acquires a bearer header for an elevated `scopes` set at call time. MSAL
   * returns a cached/refreshed token silently once the account has consented
   * to `scopes` (e.g. via a prior interactive step or admin consent).
   * Throws {@link GraphConsentRequiredError} — never a raw MSAL error — when
   * the scope hasn't been consented to yet, so callers get an actionable
   * message instead of a crash.
   */
  private async elevatedAuthHeader(scopes: string[]): Promise<string> {
    const token = await ensureGraphToken(this.clientId, scopes);
    if (!token) {
      throw new GraphConsentRequiredError(NEEDS_ELEVATION_MESSAGE);
    }
    return `Bearer ${token}`;
  }

  private async graphGet<T>(url: string, authHeader: string = this.token): Promise<T> {
    const response = await fetch(url, {
      headers: { Authorization: authHeader, "Content-Type": "application/json" },
    });
    if (!response.ok) {
      throw new Error(`Graph API error: ${response.statusText}`);
    }
    return (await response.json()) as T;
  }

  private toSummary(msg: GraphMessage): EmailSummary {
    return {
      id: msg.id,
      subject: msg.subject ?? "(no subject)",
      from: msg.from?.emailAddress?.address ?? "",
      receivedAt: msg.receivedDateTime,
      isRead: msg.isRead,
      preview: (msg.body?.content ?? "").slice(0, 200),
    };
  }

  async listEmails(filter: ListFilter): Promise<EmailSummary[]> {
    const today = new Date().toISOString().split("T")[0];
    const sevenDaysAgo = new Date(Date.now() - 7 * 24 * 60 * 60 * 1000).toISOString().split("T")[0];

    let filterParam = "";
    if (filter === "today") {
      filterParam = `receivedDateTime ge ${today}T00:00:00Z`;
    } else if (filter === "unread") {
      filterParam = "isRead eq false";
    } else if (filter === "needs_reply") {
      filterParam = `isRead eq false and receivedDateTime ge ${sevenDaysAgo}T00:00:00Z`;
    }

    const url =
      `${GRAPH_BASE}/me/messages?${GRAPH_FIELDS}` +
      `&$filter=${encodeURIComponent(filterParam)}` +
      `&$orderby=${encodeURIComponent("receivedDateTime desc")}` +
      `&$top=50`;

    const data = await this.graphGet<{ value: GraphMessage[] }>(url);
    return data.value.map((m) => this.toSummary(m));
  }

  async searchEmails(options: SearchOptions): Promise<EmailSummary[]> {
    const params = new URLSearchParams();
    params.set("$select", "id,subject,from,receivedDateTime,isRead,body");
    params.set("$top", "50");

    if (options.query) {
      // Graph /me/messages rejects $search combined with $orderby or $filter
      // (400 InvalidRequest). Use a KQL $search phrase only, folding the
      // sender and date bounds into it via KQL property restrictions
      // (`from:`, `received>=`/`received<=`). Graph orders search results by
      // relevance/date automatically.
      const terms = [options.query];
      if (options.from) terms.push(`from:${options.from}`);
      if (isIsoDate(options.dateFrom)) terms.push(`received>=${options.dateFrom}`);
      if (isIsoDate(options.dateTo)) terms.push(`received<=${options.dateTo}`);
      params.set("$search", `"${escapeODataQuoted(terms.join(" "))}"`);
    } else {
      params.set("$orderby", "receivedDateTime desc");
      const filters: string[] = [];
      if (options.from)
        filters.push(`from/emailAddress/address eq '${escapeODataLiteral(options.from)}'`);
      if (isIsoDate(options.dateFrom))
        filters.push(`receivedDateTime ge ${options.dateFrom}T00:00:00Z`);
      if (isIsoDate(options.dateTo))
        filters.push(`receivedDateTime le ${options.dateTo}T23:59:59Z`);
      if (filters.length > 0) params.set("$filter", filters.join(" and "));
    }

    const url = `${GRAPH_BASE}/me/messages?${params.toString()}`;
    const data = await this.graphGet<{ value: GraphMessage[] }>(url);
    return data.value.map((m) => this.toSummary(m));
  }

  async getEmailBody(itemId: string): Promise<string> {
    const url = `${GRAPH_BASE}/me/messages/${encodeURIComponent(itemId)}?$select=body`;
    const msg = await this.graphGet<{ body: { content: string } }>(url);
    return msg.body?.content ?? "";
  }

  async draftNewEmail(to: string, subject: string, body: string): Promise<void> {
    openComposeWindow(to, subject, body);
  }

  async replyToEmail(_itemId: string, body: string): Promise<void> {
    openReplyWindow(body);
  }

  async listCalendarEvents(fromIso: string, toIso: string): Promise<CalendarEvent[]> {
    const params = new URLSearchParams({
      startDateTime: fromIso,
      endDateTime: toIso,
      $select: "subject,start,end,organizer,location",
      $orderby: "start/dateTime",
      $top: "50",
    });
    const url = `${GRAPH_BASE}/me/calendarView?${params.toString()}`;
    const authHeader = await this.elevatedAuthHeader(FEATURE_SCOPES.calendarsRead);
    const data = await this.graphGet<{ value: GraphCalendarEvent[] }>(url, authHeader);
    return data.value.map((e) => this.toCalendarEvent(e));
  }

  private toCalendarEvent(event: GraphCalendarEvent): CalendarEvent {
    return {
      id: event.id,
      subject: event.subject ?? "(no subject)",
      start: event.start?.dateTime ?? "",
      end: event.end?.dateTime ?? "",
      organizer: event.organizer?.emailAddress?.address ?? "",
      location: event.location?.displayName ?? "",
    };
  }

  async listFolders(): Promise<MailFolder[]> {
    const url = `${GRAPH_BASE}/me/mailFolders?$top=100`;
    const data = await this.graphGet<{ value: Array<{ id: string; displayName: string }> }>(url);
    return data.value.map((f) => ({ id: f.id, displayName: f.displayName }));
  }

  private async graphWrite(
    url: string,
    method: "POST" | "PATCH" | "DELETE",
    body: unknown | undefined,
    authHeader: string
  ): Promise<void> {
    const response = await fetch(url, {
      method,
      headers: { Authorization: authHeader, "Content-Type": "application/json" },
      body: body === undefined ? undefined : JSON.stringify(body),
    });
    if (!response.ok) {
      throw new Error(`Graph API error: ${response.statusText}`);
    }
  }

  private async graphPostJson<T>(url: string, body: unknown, authHeader: string): Promise<T> {
    const response = await fetch(url, {
      method: "POST",
      headers: { Authorization: authHeader, "Content-Type": "application/json" },
      body: JSON.stringify(body),
    });
    if (!response.ok) {
      throw new Error(`Graph API error: ${response.statusText}`);
    }
    return (await response.json()) as T;
  }

  async moveEmail(itemId: string, folderId: string): Promise<void> {
    const url = `${GRAPH_BASE}/me/messages/${encodeURIComponent(itemId)}/move`;
    const authHeader = await this.elevatedAuthHeader(FEATURE_SCOPES.mailReadWrite);
    await this.graphWrite(url, "POST", { destinationId: folderId }, authHeader);
  }

  async applyCategories(itemId: string, categories: string[]): Promise<void> {
    const url = `${GRAPH_BASE}/me/messages/${encodeURIComponent(itemId)}`;
    const authHeader = await this.elevatedAuthHeader(FEATURE_SCOPES.mailReadWrite);
    await this.graphWrite(url, "PATCH", { categories }, authHeader);
  }

  // NON-destructive — creates a new mailbox folder, at the root or nested
  // under `parentFolderId`. Never requires user confirmation (agent-loop.ts).
  async createFolder(name: string, parentFolderId?: string): Promise<MailFolder> {
    const url = parentFolderId
      ? `${GRAPH_BASE}/me/mailFolders/${encodeURIComponent(parentFolderId)}/childFolders`
      : `${GRAPH_BASE}/me/mailFolders`;
    const authHeader = await this.elevatedAuthHeader(FEATURE_SCOPES.mailReadWrite);
    const data = await this.graphPostJson<{ id: string; displayName: string }>(
      url,
      { displayName: name },
      authHeader
    );
    return { id: data.id, displayName: data.displayName };
  }

  // DESTRUCTIVE (soft delete) — moves the folder to Deleted Items, recoverable
  // by the user. Callers (agent-loop.ts) must confirm before invoking this.
  async deleteFolder(folderId: string): Promise<void> {
    const url = `${GRAPH_BASE}/me/mailFolders/${encodeURIComponent(folderId)}`;
    const authHeader = await this.elevatedAuthHeader(FEATURE_SCOPES.mailReadWrite);
    await this.graphWrite(url, "DELETE", undefined, authHeader);
  }

  // DESTRUCTIVE (soft delete) — moves the message to Deleted Items, recoverable
  // by the user. Callers (agent-loop.ts) must confirm before invoking this.
  async deleteEmail(messageId: string): Promise<void> {
    const url = `${GRAPH_BASE}/me/messages/${encodeURIComponent(messageId)}`;
    const authHeader = await this.elevatedAuthHeader(FEATURE_SCOPES.mailReadWrite);
    await this.graphWrite(url, "DELETE", undefined, authHeader);
  }
}

// ─── UnavailableMailboxAdapter ────────────────────────────────────────────────
// Graceful degradation: a Graph client ID is configured but no token could be
// acquired (consent declined, sign-in cancelled). Mailbox-wide reads return a
// clear "connect your account" message; compose actions still work via Office.js.

export class UnavailableMailboxAdapter implements MailboxAdapter {
  readonly type = "unavailable" as const;

  async listEmails(): Promise<EmailSummary[]> {
    throw new Error(CONNECT_ACCOUNT_MESSAGE);
  }

  async searchEmails(): Promise<EmailSummary[]> {
    throw new Error(CONNECT_ACCOUNT_MESSAGE);
  }

  async getEmailBody(): Promise<string> {
    throw new Error(CONNECT_ACCOUNT_MESSAGE);
  }

  async draftNewEmail(to: string, subject: string, body: string): Promise<void> {
    openComposeWindow(to, subject, body);
  }

  async replyToEmail(_itemId: string, body: string): Promise<void> {
    openReplyWindow(body);
  }

  async listCalendarEvents(): Promise<CalendarEvent[]> {
    throw new Error(CONNECT_ACCOUNT_MESSAGE);
  }

  async listFolders(): Promise<MailFolder[]> {
    throw new Error(CONNECT_ACCOUNT_MESSAGE);
  }

  async moveEmail(): Promise<void> {
    throw new Error(CONNECT_ACCOUNT_MESSAGE);
  }

  async applyCategories(itemId: string, categories: string[]): Promise<void> {
    return applyCategoriesToCurrentItem(itemId, categories);
  }

  async createFolder(): Promise<MailFolder> {
    throw new Error(CONNECT_ACCOUNT_MESSAGE);
  }

  async deleteFolder(): Promise<void> {
    throw new Error(CONNECT_ACCOUNT_MESSAGE);
  }

  async deleteEmail(): Promise<void> {
    throw new Error(CONNECT_ACCOUNT_MESSAGE);
  }
}

// ─── Capability detection ─────────────────────────────────────────────────────

/**
 * Selects the mailbox adapter on page load. The client ID resolves from the
 * Settings override first, then the hardcoded {@link GRAPH_CLIENT_ID} default.
 * Only silent (non-interactive) token acquisition is attempted here — this
 * must never pop up a sign-in window on load:
 *  - No client ID, or the host has no NAA support (on-premises Exchange) →
 *    OfficeJsAdapter (EWS).
 *  - A client ID resolves, NAA is supported, and a cached token is acquired
 *    silently → GraphAdapter (Exchange Online).
 *  - A client ID resolves and NAA is supported but no cached token →
 *    UnavailableMailboxAdapter (graceful degrade; user must connect via
 *    {@link connectGraphAdapter} from a user gesture).
 */
export async function detectAdapter(settings: AddinSettings): Promise<MailboxAdapter> {
  const clientId = settings.graphClientId || GRAPH_CLIENT_ID;
  // No Graph app configured, or the host has no NAA (on-premises Exchange):
  // use EWS via Office.js. Never trigger interactive auth here (page load).
  if (!clientId || !isNaaSupported()) {
    debugLog("adapter", "officejs (ews)");
    return new OfficeJsAdapter();
  }
  const token = await getGraphTokenSilent(clientId);
  if (token) {
    debugLog("adapter", "graph");
    return new GraphAdapter(`Bearer ${token}`, clientId);
  }
  debugLog("adapter", "unavailable (not signed in)");
  return new UnavailableMailboxAdapter();
}

/**
 * Interactive sign-in for Graph. Call ONLY from a user-gesture handler.
 * Returns a GraphAdapter on success, else UnavailableMailboxAdapter.
 *
 * Only requests {@link BASELINE_SCOPES} (Mail.Read, User.Read) — this is the
 * incremental-consent connect flow: basic connect succeeds even when a
 * tenant/app registration hasn't granted the elevated scopes (Mail.ReadWrite,
 * Calendars.Read) that triage-move/categories and calendar grounding need.
 * `GraphAdapter` acquires those elevated scopes lazily, at the point of use.
 */
export async function connectGraphAdapter(settings: AddinSettings): Promise<MailboxAdapter> {
  const clientId = settings.graphClientId || GRAPH_CLIENT_ID;
  const token = await getGraphTokenInteractive(clientId);
  if (token) {
    debugLog("adapter", "graph (connected)");
    return new GraphAdapter(`Bearer ${token}`, clientId);
  }
  debugLog("adapter", "unavailable (connect failed)");
  return new UnavailableMailboxAdapter();
}
