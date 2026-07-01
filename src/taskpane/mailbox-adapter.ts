import type { AddinSettings } from "./settings";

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

export interface MailboxAdapter {
  readonly type: "graph" | "officejs";
  listEmails(filter: ListFilter, folder?: string): Promise<EmailSummary[]>;
  searchEmails(options: SearchOptions): Promise<EmailSummary[]>;
  getEmailBody(itemId: string): Promise<string>;
  draftNewEmail(to: string, subject: string, body: string): Promise<void>;
  replyToEmail(itemId: string, body: string): Promise<void>;
}

// ─── EWS helpers ────────────────────────────────────────────────────────────

const EWS_NS = {
  SOAP: "http://schemas.xmlsoap.org/soap/envelope/",
  T: "http://schemas.microsoft.com/exchange/services/2006/types",
  M: "http://schemas.microsoft.com/exchange/services/2006/messages",
};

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
    return new Promise((resolve, reject) => {
      Office.context.mailbox.makeEwsRequestAsync(xml, (result: Office.AsyncResult<string>) => {
        if (result.status === Office.AsyncResultStatus.Failed) {
          reject(new Error(result.error?.message ?? "EWS request failed"));
          return;
          }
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

    const dateRestriction = (options.dateFrom || options.dateTo) ? `
            <t:And>
                ${options.dateFrom ? `<t:IsGreaterThanOrEqualTo>
                    <t:FieldURI FieldURI="item:DateTimeReceived"/>
                    <t:FieldURIOrConstant><t:Constant Value="${options.dateFrom}T00:00:00Z"/></t:FieldURIOrConstant>
                </t:IsGreaterThanOrEqualTo>` : ""}
                ${options.dateTo ? `<t:IsLessThanOrEqualTo>
                    <t:FieldURI FieldURI="item:DateTimeReceived"/>
                    <t:FieldURIOrConstant><t:Constant Value="${options.dateTo}T23:59:59Z"/></t:FieldURIOrConstant>
                </t:IsLessThanOrEqualTo>` : ""}
            </t:And>` : "";

    const queryString = queryParts.length > 0 ? queryParts.join(" ") : undefined;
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
                    <t:ItemId Id="${itemId}"/>
                </m:ItemIds>
            </m:GetItem>`);
    const doc = await this.makeEwsRequest(xml);
    return tag(doc, "Body")?.textContent ?? "";
    }

  async draftNewEmail(to: string, subject: string, body: string): Promise<void> {
    Office.context.mailbox.displayNewMessageForm({
        toRecipients: [to],
        subject,
        htmlBody: `<p>${body.replace(/\n/g, "<br>")}</p>`,
        });
      }

  async replyToEmail(_itemId: string, body: string): Promise<void> {
    // displayReplyForm is on the current item, not on Mailbox — Office.js reply
    // always targets the currently selected item. _itemId is accepted for
    // interface consistency with GraphAdapter.
    const item = Office.context.mailbox.item;
    if (!item) throw new Error("No active mail item");
    item.displayReplyForm({
        htmlBody: `<p>${body.replace(/\n/g, "<br>")}</p>`,
        });
      }
}

// ─── Capability detection (Graph added in Task 4) ────────────────────────────

export async function detectAdapter(): Promise<MailboxAdapter> {
  return new OfficeJsAdapter();
}
