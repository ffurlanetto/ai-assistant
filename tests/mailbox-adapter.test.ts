import { describe, it, expect, vi, beforeEach } from "vitest";
import {
  OfficeJsAdapter,
  GraphAdapter,
  detectAdapter,
  connectGraphAdapter,
  elevateGraphAdapter,
  reconnectGraphAdapter,
  disconnectGraphAdapter,
  getConnectedAccountName,
  getConsentScopes,
  openComposeWindow,
  openReplyWindow,
  openEmailForm,
} from "../src/taskpane/mailbox-adapter";
import { GraphConsentRequiredError } from "../src/taskpane/office-auth";
import {
  getGraphTokenSilent,
  getGraphTokenInteractive,
  getActiveGraphAccountName,
  disconnectGraph,
  ensureGraphToken,
  isNaaSupported,
  FEATURE_SCOPES,
} from "../src/taskpane/office-auth";
import type { AddinSettings } from "../src/taskpane/settings";

vi.mock("../src/taskpane/office-auth", async () => {
  const actual = await vi.importActual<typeof import("../src/taskpane/office-auth")>(
    "../src/taskpane/office-auth"
  );
  return {
    ...actual,
    getGraphTokenSilent: vi.fn(),
    getGraphTokenInteractive: vi.fn(),
    getActiveGraphAccountName: vi.fn(),
    disconnectGraph: vi.fn().mockResolvedValue(undefined),
    ensureGraphToken: vi.fn(),
    isNaaSupported: vi.fn(() => true),
  };
});

// Mutable mock so tests can simulate a hardcoded GRAPH_CLIENT_ID default.
const configMock = vi.hoisted(() => ({ GRAPH_CLIENT_ID: "" }));
vi.mock("../src/taskpane/config", () => configMock);

const BASE_SETTINGS: AddinSettings = {
  baseUrl: "https://api.openai.com/v1",
  apiKey: "sk-test",
  model: "gpt-4o-mini",
  graphClientId: "",
};

const SOAP = "http://schemas.xmlsoap.org/soap/envelope/";
const TNS = "http://schemas.microsoft.com/exchange/services/2006/types";
const MNS = "http://schemas.microsoft.com/exchange/services/2006/messages";

// Helper: build XML matching real EWS server response
function makeFindItemResponse(
  items: Array<{
    id: string;
    subject: string;
    from: string;
    received: string;
    isRead: boolean;
    body: string;
    categories?: string[];
  }>
): string {
  const itemsXml = items
    .map(
      (item) => `
        <t:Message>
          <t:ItemId Id="${item.id}" ChangeKey="CK1"/>
          <t:Subject>${item.subject}</t:Subject>
          <t:DateTimeReceived>${item.received}</t:DateTimeReceived>
          <t:From><t:Mailbox><t:EmailAddress>${item.from}</t:EmailAddress></t:Mailbox></t:From>
          <t:IsRead>${item.isRead}</t:IsRead>
          <t:Body BodyType="Text">${item.body}</t:Body>
          ${
            item.categories
              ? `<t:Categories>${item.categories
                  .map((c) => `<t:String>${c}</t:String>`)
                  .join("")}</t:Categories>`
              : ""
          }
        </t:Message>`
    )
    .join("");
  return `<?xml version="1.0" encoding="utf-8"?>
<soap:Envelope xmlns:soap="${SOAP}" xmlns:t="${TNS}" xmlns:m="${MNS}">
   <soap:Header><t:RequestServerVersion Version="Exchange2013"/></soap:Header>
   <soap:Body>
      <m:FindItemResponse>
         <m:ResponseMessages>
            <m:FindItemResponseMessage ResponseClass="Success">
               <m:ResponseCode>NoError</m:ResponseCode>
               <m:RootFolder>
                  <t:Items>${itemsXml}</t:Items>
               </m:RootFolder>
            </m:FindItemResponseMessage>
         </m:ResponseMessages>
      </m:FindItemResponse>
   </soap:Body>
</soap:Envelope>`;
}

function makeGetItemResponse(body: string): string {
  return `<?xml version="1.0" encoding="utf-8"?>
<soap:Envelope xmlns:soap="${SOAP}" xmlns:t="${TNS}" xmlns:m="${MNS}">
   <soap:Header><t:RequestServerVersion Version="Exchange2013"/></soap:Header>
   <soap:Body>
      <m:GetItemResponse>
         <m:ResponseMessages>
            <m:GetItemResponseMessage ResponseClass="Success">
               <m:ResponseCode>NoError</m:ResponseCode>
               <m:Items>
                  <t:Message><t:Body BodyType="Text">${body}</t:Body></t:Message>
               </m:Items>
            </m:GetItemResponseMessage>
         </m:ResponseMessages>
      </m:GetItemResponse>
   </soap:Body>
</soap:Envelope>`;
}

describe("shared compose/reply helpers", () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it("OpenComposeWindow_WithMultilineBody_ConvertsNewlinesToBrTagsInHtmlBody", () => {
    openComposeWindow("to@example.com", "Subject", "Line one\nLine two\nLine three");
    expect(Office.context.mailbox.displayNewMessageForm).toHaveBeenCalledWith({
      toRecipients: ["to@example.com"],
      subject: "Subject",
      htmlBody: "<p>Line one<br>Line two<br>Line three</p>",
    });
  });

  it("OpenReplyWindow_WithMultilineBody_ConvertsNewlinesToBrTagsInHtmlBody", () => {
    openReplyWindow("First line\nSecond line");
    expect(Office.context.mailbox.item.displayReplyForm).toHaveBeenCalledWith({
      htmlBody: "<p>First line<br>Second line</p>",
    });
  });

  it("OpenReplyWindow_WhenNoActiveItem_ThrowsError", () => {
    const originalItem = Office.context.mailbox.item;
    // @ts-expect-error simulating no active mail item
    Office.context.mailbox.item = undefined;
    try {
      expect(() => openReplyWindow("body")).toThrow("No active mail item");
    } finally {
      Office.context.mailbox.item = originalItem;
    }
  });

  it("OpenEmailForm_WithOfficejsAdapterType_CallsDisplayMessageFormWithIdUnchanged", () => {
    openEmailForm("AAMk-ews-id", "officejs");
    expect(Office.context.mailbox.convertToEwsId).not.toHaveBeenCalled();
    expect(Office.context.mailbox.displayMessageForm).toHaveBeenCalledWith("AAMk-ews-id");
  });

  it("OpenEmailForm_WithGraphAdapterType_ConvertsToEwsIdBeforeDisplayMessageForm", () => {
    openEmailForm("AAMk-rest-id", "graph");
    expect(Office.context.mailbox.convertToEwsId).toHaveBeenCalledWith("AAMk-rest-id", "v2.0");
    expect(Office.context.mailbox.displayMessageForm).toHaveBeenCalledWith("ews-AAMk-rest-id");
  });
});

describe("OfficeJsAdapter", () => {
  let adapter: OfficeJsAdapter;

  beforeEach(() => {
    vi.clearAllMocks();
    adapter = new OfficeJsAdapter();
  });

  it("OfficeJsAdapter_Type_IsOfficejs", () => {
    expect(adapter.type).toBe("officejs");
  });

  it("ListEmails_WithTodayFilter_SendsEwsRequestAndReturnsEmailSummaries", async () => {
    const xml = makeFindItemResponse([
      {
        id: "msg1",
        subject: "Hello",
        from: "alice@example.com",
        received: "2026-06-30T09:00:00Z",
        isRead: false,
        body: "Body text here",
      },
    ]);
    vi.mocked(Office.context.mailbox.makeEwsRequestAsync).mockImplementation(
      (_: unknown, cb: (r: { status: string; value: string }) => void) => {
        cb({ status: "succeeded", value: xml });
      }
    );

    const results = await adapter.listEmails("today");

    expect(results).toHaveLength(1);
    expect(results[0].id).toBe("msg1");
    expect(results[0].subject).toBe("Hello");
    expect(results[0].from).toBe("alice@example.com");
    expect(results[0].isRead).toBe(false);
    expect(results[0].preview).toBe("Body text here");
  });

  it("ListEmails_EwsMessageWithCategories_MapsCategoriesArray", async () => {
    const xml = makeFindItemResponse([
      {
        id: "msg1",
        subject: "Hello",
        from: "alice@example.com",
        received: "2026-06-30T09:00:00Z",
        isRead: false,
        body: "Body",
        categories: ["Invoice", "Finance"],
      },
    ]);
    vi.mocked(Office.context.mailbox.makeEwsRequestAsync).mockImplementation(
      (_: unknown, cb: (r: { status: string; value: string }) => void) => {
        cb({ status: "succeeded", value: xml });
      }
    );
    const results = await adapter.listEmails("recent");
    expect(results[0].categories).toEqual(["Invoice", "Finance"]);
  });

  it("ListEmails_EwsMessageWithoutCategories_DefaultsToEmptyArray", async () => {
    const xml = makeFindItemResponse([
      { id: "m2", subject: "Hi", from: "b@x.com", received: "2026-06-30T09:00:00Z", isRead: true, body: "B" },
    ]);
    vi.mocked(Office.context.mailbox.makeEwsRequestAsync).mockImplementation(
      (_: unknown, cb: (r: { status: string; value: string }) => void) => {
        cb({ status: "succeeded", value: xml });
      }
    );
    const results = await adapter.listEmails("recent");
    expect(results[0].categories).toEqual([]);
  });

  it("ListEmails_WhenEwsFails_ThrowsError", async () => {
    vi.mocked(Office.context.mailbox.makeEwsRequestAsync).mockImplementation(
      (_: unknown, cb: (r: { status: string; error: { message: string } }) => void) => {
        cb({ status: "failed", error: { message: "EWS error" } });
      }
    );
    await expect(adapter.listEmails("today")).rejects.toThrow("EWS error");
  });

  it("SearchEmails_WithQuery_SendsQueryStringAndReturnsResults", async () => {
    const xml = makeFindItemResponse([
      {
        id: "msg2",
        subject: "Budget Q3",
        from: "bob@example.com",
        received: "2026-06-29T14:00:00Z",
        isRead: true,
        body: "Please review the budget",
      },
    ]);
    vi.mocked(Office.context.mailbox.makeEwsRequestAsync).mockImplementation(
      (_: unknown, cb: (r: { status: string; value: string }) => void) => {
        cb({ status: "succeeded", value: xml });
      }
    );

    const results = await adapter.searchEmails({ query: "budget" });

    expect(results).toHaveLength(1);
    expect(results[0].subject).toBe("Budget Q3");
  });

  it("GetEmailBody_WithItemId_SendsGetItemAndReturnsBody", async () => {
    const xml = makeGetItemResponse("Full body text of the email");
    vi.mocked(Office.context.mailbox.makeEwsRequestAsync).mockImplementation(
      (_: unknown, cb: (r: { status: string; value: string }) => void) => {
        cb({ status: "succeeded", value: xml });
      }
    );

    const body = await adapter.getEmailBody("msg1");

    expect(body).toBe("Full body text of the email");
  });

  it("DraftNewEmail_CallsDisplayNewMessageForm", async () => {
    await adapter.draftNewEmail("to@example.com", "Subject", "Body");
    expect(Office.context.mailbox.displayNewMessageForm).toHaveBeenCalledWith(
      expect.objectContaining({ toRecipients: ["to@example.com"], subject: "Subject" })
    );
  });

  it("ReplyToEmail_CallsDisplayReplyForm", async () => {
    await adapter.replyToEmail("msg1", "My reply text");
    expect(Office.context.mailbox.item.displayReplyForm).toHaveBeenCalledWith(
      expect.objectContaining({ htmlBody: expect.stringContaining("My reply text") })
    );
  });

  it("ListCalendarEvents_ThrowsGraphRequiredMessage", async () => {
    await expect(adapter.listCalendarEvents("2026-07-01", "2026-07-08")).rejects.toThrow(
      /Calendar requires Graph/i
    );
  });

  it("CreateEvent_ThrowsGraphRequiredMessage", async () => {
    await expect(
      adapter.createEvent({
        subject: "Sync",
        start: "2026-07-21T14:00:00",
        end: "2026-07-21T14:30:00",
      })
    ).rejects.toThrow(/Calendar actions require Graph/i);
  });

  it("RespondToEvent_ThrowsGraphRequiredMessage", async () => {
    await expect(adapter.respondToEvent("evt1", "accept")).rejects.toThrow(
      /Calendar actions require Graph/i
    );
  });

  it("ListFolders_ThrowsGraphRequiredMessage", async () => {
    await expect(adapter.listFolders()).rejects.toThrow(/requires Graph/i);
  });

  it("MoveEmail_ThrowsGraphRequiredMessage", async () => {
    await expect(adapter.moveEmail("msg1", "folder1")).rejects.toThrow(/requires Graph/i);
  });

  it("CreateFolder_ThrowsGraphRequiredMessage", async () => {
    await expect(adapter.createFolder("Projects")).rejects.toThrow(/requires Graph/i);
  });

  it("DeleteFolder_ThrowsGraphRequiredMessage", async () => {
    await expect(adapter.deleteFolder("folder1")).rejects.toThrow(/requires Graph/i);
  });

  it("DeleteEmail_ThrowsGraphRequiredMessage", async () => {
    await expect(adapter.deleteEmail("msg1")).rejects.toThrow(/requires Graph/i);
  });

  it("ApplyCategories_ForCurrentItem_CallsCategoriesAddAsync", async () => {
    vi.mocked(Office.context.mailbox.item.categories.addAsync).mockImplementation(
      (_cats: string[], cb: (r: { status: string }) => void) => cb({ status: "succeeded" })
    );
    await adapter.applyCategories("msg1", ["Invoice"]);
    expect(Office.context.mailbox.item.categories.addAsync).toHaveBeenCalledWith(
      ["Invoice"],
      expect.any(Function)
    );
  });

  it("ListLabels_ThrowsGraphRequiredMessage", async () => {
    await expect(adapter.listLabels()).rejects.toThrow(/requires Graph/i);
  });

  it("CreateLabel_ThrowsGraphRequiredMessage", async () => {
    await expect(adapter.createLabel("Finance")).rejects.toThrow(/requires Graph/i);
  });

  it("ApplyLabel_ThrowsGraphRequiredMessage", async () => {
    await expect(adapter.applyLabel("msg1", ["Invoice"])).rejects.toThrow(/requires Graph/i);
  });

  it("RemoveLabel_ThrowsGraphRequiredMessage", async () => {
    await expect(adapter.removeLabel("msg1", ["Invoice"])).rejects.toThrow(/requires Graph/i);
  });

  it("ListRetentionLabels_ThrowsGraphRequiredMessage", async () => {
    await expect(adapter.listRetentionLabels()).rejects.toThrow(/requires Graph/i);
  });

  it("ApplyRetentionLabel_ThrowsGraphRequiredMessage", async () => {
    await expect(adapter.applyRetentionLabel("msg1", "ret1")).rejects.toThrow(/requires Graph/i);
  });

  it("CreateRemoteTask_ThrowsGraphRequiredMessage", async () => {
    await expect(adapter.createRemoteTask("x")).rejects.toThrow(/requires Graph/i);
  });

  it("UpdateRemoteTask_ThrowsGraphRequiredMessage", async () => {
    await expect(
      adapter.updateRemoteTask("task-1", { title: "x", done: false })
    ).rejects.toThrow(/requires Graph/i);
  });

  it("DeleteRemoteTask_ThrowsGraphRequiredMessage", async () => {
    await expect(adapter.deleteRemoteTask("task-1")).rejects.toThrow(/requires Graph/i);
  });

  it("GetSensitivityLabel_ReturnsNullNeverThrows", async () => {
    // Office.js/EWS has no sensitivity-label API at all (ADR-005) — always
    // "unavailable" to the classification gate, never a thrown error.
    await expect(adapter.getSensitivityLabel("msg1")).resolves.toBeNull();
  });
});

describe("detectAdapter", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    configMock.GRAPH_CLIENT_ID = "";
    vi.mocked(isNaaSupported).mockReturnValue(true);
  });

  it("DetectAdapter_WhenNoClientId_ReturnsOfficeJsAdapter", async () => {
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "" });
    expect(adapter.type).toBe("officejs");
    expect(getGraphTokenSilent).not.toHaveBeenCalled();
  });

  it("DetectAdapter_WhenNaaUnsupported_ReturnsOfficeJsAdapter", async () => {
    vi.mocked(isNaaSupported).mockReturnValue(false);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    expect(adapter.type).toBe("officejs");
    expect(getGraphTokenSilent).not.toHaveBeenCalled();
  });

  it("DetectAdapter_WhenNaaSupportedAndSilentToken_ReturnsGraphAdapter", async () => {
    vi.mocked(getGraphTokenSilent).mockResolvedValue("graph-token-xyz");
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    expect(adapter.type).toBe("graph");
    expect(getGraphTokenSilent).toHaveBeenCalledWith("client-123");
  });

  it("DetectAdapter_WhenNaaSupportedAndNoToken_ReturnsUnavailableAdapter", async () => {
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    expect(adapter.type).toBe("unavailable");
  });

  it("DetectAdapter_WhenSettingsOverridePresent_TakesPrecedenceOverHardcoded", async () => {
    configMock.GRAPH_CLIENT_ID = "hardcoded-app-id";
    vi.mocked(getGraphTokenSilent).mockResolvedValue("graph-token-xyz");
    await detectAdapter({ ...BASE_SETTINGS, graphClientId: "override-id" });
    expect(getGraphTokenSilent).toHaveBeenCalledWith("override-id");
  });
});

describe("connectGraphAdapter", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    configMock.GRAPH_CLIENT_ID = "";
  });

  it("ConnectGraphAdapter_WhenInteractiveToken_ReturnsGraphAdapter", async () => {
    vi.mocked(getGraphTokenInteractive).mockResolvedValue("graph-token-xyz");
    const adapter = await connectGraphAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    expect(adapter.type).toBe("graph");
    expect(getGraphTokenInteractive).toHaveBeenCalledWith("client-123");
  });

  it("ConnectGraphAdapter_WhenInteractiveFails_ReturnsUnavailableAdapter", async () => {
    vi.mocked(getGraphTokenInteractive).mockResolvedValue(null);
    const adapter = await connectGraphAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    expect(adapter.type).toBe("unavailable");
  });

  it("ConnectGraphAdapter_WhenOnlyBaselineScopesGranted_StillConnectsSuccessfully", async () => {
    // Regression test: earlier, GRAPH_SCOPES was widened to request
    // Mail.ReadWrite/Calendars.Read at connect time, so a tenant that hadn't
    // granted those scopes yet failed the whole popup consent and connect
    // silently degraded to UnavailableMailboxAdapter. Connect must only ever
    // request BASELINE_SCOPES — it must not request the interactive token
    // with any elevated scope at all.
    vi.mocked(getGraphTokenInteractive).mockResolvedValue("baseline-token-only");
    const adapter = await connectGraphAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    expect(adapter.type).toBe("graph");
    expect(getGraphTokenInteractive).toHaveBeenCalledWith("client-123");
    expect(getGraphTokenInteractive).not.toHaveBeenCalledWith(
      "client-123",
      expect.arrayContaining(["Mail.ReadWrite"])
    );
    expect(getGraphTokenInteractive).not.toHaveBeenCalledWith(
      "client-123",
      expect.arrayContaining(["Calendars.Read"])
    );

    // And an elevated operation on the resulting adapter requests its own
    // scope on demand, separately from the connect-time token.
    vi.mocked(ensureGraphToken).mockResolvedValue("elevated-token-123");
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ value: [] }) });
    await (adapter as GraphAdapter).listCalendarEvents("2026-07-01", "2026-07-08");
    expect(ensureGraphToken).toHaveBeenCalledWith("client-123", FEATURE_SCOPES.calendarsRead);
  });
});

describe("elevateGraphAdapter", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    configMock.GRAPH_CLIENT_ID = "";
  });

  it("ElevateGraphAdapter_WhenCalledWithASpecificScope_RequestsOnlyThatScopePlusBaseline", async () => {
    // I1: elevating for a label/delete tool must request only the scope that
    // tool needed (e.g. MailboxSettings.ReadWrite) plus the connect-time
    // baseline — never the full feature-scope registry, which would bundle in
    // the admin-consent-only RecordsManagement.ReadWrite.All and break the
    // popup for a non-admin user.
    vi.mocked(getGraphTokenInteractive).mockResolvedValue("elevated-token");
    const adapter = await elevateGraphAdapter(
      { ...BASE_SETTINGS, graphClientId: "client-123" },
      ["MailboxSettings.ReadWrite"]
    );
    expect(adapter.type).toBe("graph");
    expect(getGraphTokenInteractive).toHaveBeenCalledWith("client-123", [
      "Mail.Read",
      "User.Read",
      "MailboxSettings.ReadWrite",
    ]);
    expect(getGraphTokenInteractive).not.toHaveBeenCalledWith(
      "client-123",
      expect.arrayContaining(["RecordsManagement.ReadWrite.All"])
    );
  });

  it("ElevateGraphAdapter_WhenPopupFails_ReturnsUnavailableAdapter", async () => {
    vi.mocked(getGraphTokenInteractive).mockResolvedValue(null);
    const adapter = await elevateGraphAdapter(
      { ...BASE_SETTINGS, graphClientId: "client-123" },
      ["Mail.ReadWrite"]
    );
    expect(adapter.type).toBe("unavailable");
  });
});

describe("getConsentScopes", () => {
  it("GetConsentScopes_WhenGraphConsentRequiredError_ReturnsTheCarriedScopes", () => {
    const error = new GraphConsentRequiredError("needs consent", ["MailboxSettings.ReadWrite"]);
    expect(getConsentScopes(error)).toEqual(["MailboxSettings.ReadWrite"]);
  });

  it("GetConsentScopes_WhenNotAGraphConsentRequiredError_ReturnsEmptyArray", () => {
    expect(getConsentScopes(new Error("boom"))).toEqual([]);
  });
});

function makeGraphMessagesResponse(
  items: Array<{
    id: string;
    subject: string;
    fromAddress: string;
    received: string;
    isRead: boolean;
    body: string;
  }>
) {
  return {
    value: items.map((item) => ({
      id: item.id,
      subject: item.subject,
      from: { emailAddress: { name: "Sender", address: item.fromAddress } },
      receivedDateTime: item.received,
      isRead: item.isRead,
      body: { contentType: "Text", content: item.body },
    })),
  };
}

describe("GraphAdapter", () => {
  const TOKEN = "Bearer graph-token-123";
  const CLIENT_ID = "client-123";
  let adapter: GraphAdapter;

  beforeEach(() => {
    vi.clearAllMocks();
    // Baseline connect-time token only ever carries BASELINE_SCOPES; elevated
    // operations (calendar, move, categories) fetch their own scope lazily via
    // ensureGraphToken. Default it to succeed so read-path tests below don't
    // need per-test setup — scope-specific behavior is covered separately.
    vi.mocked(ensureGraphToken).mockResolvedValue("elevated-token-123");
    adapter = new GraphAdapter(TOKEN, CLIENT_ID);
  });

  it("GraphAdapter_Type_IsGraph", () => {
    expect(adapter.type).toBe("graph");
  });

  it("ListEmails_WithTodayFilter_CallsGraphWithDateFilter", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () =>
        makeGraphMessagesResponse([
          {
            id: "gm1",
            subject: "Graph email",
            fromAddress: "carol@example.com",
            received: "2026-06-30T08:00:00Z",
            isRead: true,
            body: "Graph body text",
          },
        ]),
    });

    const results = await adapter.listEmails("today");

    expect(results).toHaveLength(1);
    expect(results[0].id).toBe("gm1");
    expect(results[0].subject).toBe("Graph email");
    expect(results[0].from).toBe("carol@example.com");
    const url = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0][0] as string;
    expect(url).toContain("graph.microsoft.com");
    expect(url).toContain("receivedDateTime");
  });

  it("ListEmails_GraphMessageWithCategories_MapsCategoriesArray", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({
        value: [
          {
            id: "gm1",
            subject: "S",
            from: { emailAddress: { name: "A", address: "a@x.com" } },
            receivedDateTime: "2026-06-30T09:00:00Z",
            isRead: false,
            body: { contentType: "text", content: "B" },
            categories: ["Red category"],
          },
        ],
      }),
    });
    const results = await adapter.listEmails("recent");
    expect(results[0].categories).toEqual(["Red category"]);
  });

  it("ListEmails_GraphRecentFilter_OmitsFilterAndSelectsCategories", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ value: [] }) });
    await adapter.listEmails("recent");
    const url = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0][0] as string;
    expect(url).toContain("categories");
    expect(url).not.toContain("$filter=");
    expect(url).toContain("receivedDateTime%20desc");
  });

  it("SearchEmails_WithQuery_CallsGraphSearchEndpoint", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => makeGraphMessagesResponse([]),
    });

    await adapter.searchEmails({ query: "budget" });

    const url = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0][0] as string;
    expect(url).toContain("search=");
    // Graph /me/messages returns 400 if $search is combined with $orderby/$filter.
    expect(url).not.toContain("orderby");
    expect(url).not.toContain("filter");
  });

  it("SearchEmails_WithQueryAndSender_FoldsSenderIntoSearchNotFilter", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => makeGraphMessagesResponse([]),
    });

    await adapter.searchEmails({ query: "budget", from: "bob@example.com" });

    const decoded = decodeURIComponent(
      (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0][0] as string
    );
    expect(decoded).toContain("$search=");
    expect(decoded).toContain("from:bob@example.com");
    expect(decoded).not.toContain("$filter");
    expect(decoded).not.toContain("$orderby");
  });

  it("SearchEmails_WithQueryAndDateRange_IncludesReceivedInKql", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => makeGraphMessagesResponse([]),
    });

    await adapter.searchEmails({ query: "budget", dateFrom: "2026-06-01", dateTo: "2026-06-30" });

    const decoded = decodeURIComponent(
      (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0][0] as string
    );
    expect(decoded).toContain("$search=");
    expect(decoded).toContain("received>=2026-06-01");
    expect(decoded).toContain("received<=2026-06-30");
    expect(decoded).not.toContain("$filter");
    expect(decoded).not.toContain("$orderby");
  });

  it("SearchEmails_WithoutQuery_UsesFilterAndOrderby", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => makeGraphMessagesResponse([]),
    });

    await adapter.searchEmails({ from: "bob@example.com" });

    const decoded = decodeURIComponent(
      (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0][0] as string
    );
    expect(decoded).toContain("$filter=");
    expect(decoded).toContain("$orderby=");
    expect(decoded).not.toContain("$search=");
  });

  it("GetEmailBody_WithItemId_CallsGraphMessageEndpoint", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ body: { contentType: "Text", content: "Full email body" } }),
    });

    const body = await adapter.getEmailBody("gm1");

    expect(body).toBe("Full email body");
    const url = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0][0] as string;
    expect(url).toContain("/me/messages/gm1");
  });

  it("ListEmails_WhenGraphReturnsError_ThrowsError", async () => {
    global.fetch = vi
      .fn()
      .mockResolvedValue({ ok: false, status: 401, statusText: "Unauthorized" });
    await expect(adapter.listEmails("today")).rejects.toThrow("Graph API error: Unauthorized");
  });

  it("ListCalendarEvents_WithDateRange_CallsCalendarViewAndReturnsEvents", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({
        value: [
          {
            id: "evt1",
            subject: "Team sync",
            start: { dateTime: "2026-07-03T09:00:00.0000000", timeZone: "UTC" },
            end: { dateTime: "2026-07-03T09:30:00.0000000", timeZone: "UTC" },
            organizer: { emailAddress: { name: "Alice", address: "alice@example.com" } },
            location: { displayName: "Room 42" },
          },
        ],
      }),
    });

    const events = await adapter.listCalendarEvents("2026-07-01", "2026-07-08");

    expect(events).toHaveLength(1);
    expect(events[0]).toEqual({
      id: "evt1",
      subject: "Team sync",
      start: "2026-07-03T09:00:00.0000000",
      end: "2026-07-03T09:30:00.0000000",
      organizer: "alice@example.com",
      location: "Room 42",
    });
    const url = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0][0] as string;
    expect(url).toContain("/me/calendarView");
    expect(url).toContain("startDateTime=2026-07-01");
    expect(url).toContain("endDateTime=2026-07-08");
    expect(url).toContain("%24orderby=start%2FdateTime");
  });

  it("ListCalendarEvents_WhenGraphReturnsError_ThrowsError", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 403, statusText: "Forbidden" });
    await expect(adapter.listCalendarEvents("2026-07-01", "2026-07-08")).rejects.toThrow(
      "Graph API error: Forbidden"
    );
  });

  it("ListCalendarEvents_RequestsCalendarsReadScopeOnDemand", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ value: [] }) });
    await adapter.listCalendarEvents("2026-07-01", "2026-07-08");
    expect(ensureGraphToken).toHaveBeenCalledWith(CLIENT_ID, FEATURE_SCOPES.calendarsRead);
  });

  it("ListCalendarEvents_WhenScopeNotYetConsented_ThrowsNeedsPermissionError", async () => {
    vi.mocked(ensureGraphToken).mockResolvedValue(null);
    global.fetch = vi.fn();
    await expect(adapter.listCalendarEvents("2026-07-01", "2026-07-08")).rejects.toThrow(
      /needs additional mailbox permission/i
    );
    expect(global.fetch).not.toHaveBeenCalled();
  });

  it("CreateEvent_WithMinimalFields_PostsToEventsEndpoint", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ id: "evt-new-1" }),
    });

    const eventId = await adapter.createEvent({
      subject: "Team sync",
      start: "2026-07-21T14:00:00",
      end: "2026-07-21T14:30:00",
    });

    expect(eventId).toBe("evt-new-1");
    const [url, init] = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0] as [
      string,
      { method: string; body: string },
    ];
    expect(url).toBe("https://graph.microsoft.com/v1.0/me/events");
    expect(init.method).toBe("POST");
    const body = JSON.parse(init.body);
    expect(body.subject).toBe("Team sync");
    expect(body.start).toEqual({
      dateTime: "2026-07-21T14:00:00",
      timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone,
    });
    expect(body.end).toEqual({
      dateTime: "2026-07-21T14:30:00",
      timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone,
    });
    expect(body.attendees).toBeUndefined();
    expect(body.body).toBeUndefined();
  });

  it("CreateEvent_WithAttendeesAndBody_IncludesThemInPayload", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ id: "evt-new-2" }),
    });

    await adapter.createEvent({
      subject: "Kickoff",
      start: "2026-07-21T14:00:00",
      end: "2026-07-21T14:30:00",
      attendees: ["alice@example.com", "bob@example.com"],
      body: "Agenda: intros",
    });

    const [, init] = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0] as [
      string,
      { body: string },
    ];
    const body = JSON.parse(init.body);
    expect(body.attendees).toEqual([
      { emailAddress: { address: "alice@example.com" }, type: "required" },
      { emailAddress: { address: "bob@example.com" }, type: "required" },
    ]);
    expect(body.body).toEqual({ contentType: "text", content: "Agenda: intros" });
  });

  it("CreateEvent_WithTrailingZOnDateTime_StripsOffsetBeforeSending", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ id: "evt-3" }) });

    await adapter.createEvent({
      subject: "UTC input",
      start: "2026-07-21T14:00:00Z",
      end: "2026-07-21T14:30:00+02:00",
    });

    const [, init] = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0] as [
      string,
      { body: string },
    ];
    const body = JSON.parse(init.body);
    expect(body.start.dateTime).toBe("2026-07-21T14:00:00");
    expect(body.end.dateTime).toBe("2026-07-21T14:30:00");
  });

  it("CreateEvent_RequestsCalendarsReadWriteScopeOnDemand", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ id: "evt-4" }) });
    await adapter.createEvent({
      subject: "S",
      start: "2026-07-21T14:00:00",
      end: "2026-07-21T14:30:00",
    });
    expect(ensureGraphToken).toHaveBeenCalledWith(CLIENT_ID, FEATURE_SCOPES.calendarsReadWrite);
  });

  it("CreateEvent_WhenGraphReturnsError_ThrowsError", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 400, statusText: "Bad Request" });
    await expect(
      adapter.createEvent({ subject: "S", start: "2026-07-21T14:00:00", end: "2026-07-21T14:30:00" })
    ).rejects.toThrow("Graph API error: Bad Request");
  });

  it("CreateEvent_WhenScopeNotYetConsented_ThrowsNeedsPermissionError", async () => {
    vi.mocked(ensureGraphToken).mockResolvedValue(null);
    global.fetch = vi.fn();
    await expect(
      adapter.createEvent({ subject: "S", start: "2026-07-21T14:00:00", end: "2026-07-21T14:30:00" })
    ).rejects.toThrow(/needs additional mailbox permission/i);
    expect(global.fetch).not.toHaveBeenCalled();
  });

  it("RespondToEvent_Accept_PostsToAcceptEndpoint", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({}) });
    await adapter.respondToEvent("evt1", "accept");
    const [url, init] = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0] as [
      string,
      { method: string; body?: string },
    ];
    expect(url).toBe("https://graph.microsoft.com/v1.0/me/events/evt1/accept");
    expect(init.method).toBe("POST");
    expect(init.body).toBeUndefined();
  });

  it("RespondToEvent_Decline_PostsToDeclineEndpoint", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({}) });
    await adapter.respondToEvent("evt1", "decline");
    const [url] = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0] as [string];
    expect(url).toBe("https://graph.microsoft.com/v1.0/me/events/evt1/decline");
  });

  it("RespondToEvent_TentativelyAccept_PostsToTentativelyAcceptEndpoint", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({}) });
    await adapter.respondToEvent("evt1", "tentativelyAccept");
    const [url] = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0] as [string];
    expect(url).toBe("https://graph.microsoft.com/v1.0/me/events/evt1/tentativelyAccept");
  });

  it("RespondToEvent_RequestsCalendarsReadWriteScopeOnDemand", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({}) });
    await adapter.respondToEvent("evt1", "accept");
    expect(ensureGraphToken).toHaveBeenCalledWith(CLIENT_ID, FEATURE_SCOPES.calendarsReadWrite);
  });

  it("RespondToEvent_WhenGraphReturnsError_ThrowsError", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 404, statusText: "Not Found" });
    await expect(adapter.respondToEvent("evt1", "accept")).rejects.toThrow(
      "Graph API error: Not Found"
    );
  });

  it("RespondToEvent_WhenScopeNotYetConsented_ThrowsNeedsPermissionError", async () => {
    vi.mocked(ensureGraphToken).mockResolvedValue(null);
    global.fetch = vi.fn();
    await expect(adapter.respondToEvent("evt1", "accept")).rejects.toThrow(
      /needs additional mailbox permission/i
    );
    expect(global.fetch).not.toHaveBeenCalled();
  });

  it("ListFolders_CallsMailFoldersEndpointAndReturnsFolders", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({
        value: [
          { id: "folder1", displayName: "Finance" },
          { id: "folder2", displayName: "Newsletters" },
        ],
      }),
    });

    const folders = await adapter.listFolders();

    expect(folders).toEqual([
      { id: "folder1", displayName: "Finance" },
      { id: "folder2", displayName: "Newsletters" },
    ]);
    const url = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0][0] as string;
    expect(url).toContain("/me/mailFolders");
  });

  it("MoveEmail_PostsToMoveEndpointWithDestinationId", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({}) });

    await adapter.moveEmail("gm1", "folder1");

    const [url, init] = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0] as [
      string,
      { method: string; body: string },
    ];
    expect(url).toContain("/me/messages/gm1/move");
    expect(init.method).toBe("POST");
    expect(JSON.parse(init.body)).toEqual({ destinationId: "folder1" });
  });

  it("MoveEmail_WhenGraphReturnsError_ThrowsError", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 404, statusText: "Not Found" });
    await expect(adapter.moveEmail("gm1", "folder1")).rejects.toThrow("Graph API error: Not Found");
  });

  it("MoveEmail_RequestsMailReadWriteScopeOnDemand", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({}) });
    await adapter.moveEmail("gm1", "folder1");
    expect(ensureGraphToken).toHaveBeenCalledWith(CLIENT_ID, FEATURE_SCOPES.mailReadWrite);
  });

  it("MoveEmail_WhenScopeNotYetConsented_ThrowsNeedsPermissionError", async () => {
    vi.mocked(ensureGraphToken).mockResolvedValue(null);
    global.fetch = vi.fn();
    await expect(adapter.moveEmail("gm1", "folder1")).rejects.toThrow(
      /needs additional mailbox permission/i
    );
    expect(global.fetch).not.toHaveBeenCalled();
  });

  it("ApplyCategories_PatchesMessageEndpointWithCategories", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({}) });

    await adapter.applyCategories("gm1", ["Invoice", "Finance"]);

    const [url, init] = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0] as [
      string,
      { method: string; body: string },
    ];
    expect(url).toContain("/me/messages/gm1");
    expect(init.method).toBe("PATCH");
    expect(JSON.parse(init.body)).toEqual({ categories: ["Invoice", "Finance"] });
  });

  it("ApplyCategories_WhenGraphReturnsError_ThrowsError", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 400, statusText: "Bad Request" });
    await expect(adapter.applyCategories("gm1", ["Invoice"])).rejects.toThrow(
      "Graph API error: Bad Request"
    );
  });

  it("ApplyCategories_RequestsMailReadWriteScopeOnDemand", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({}) });
    await adapter.applyCategories("gm1", ["Invoice"]);
    expect(ensureGraphToken).toHaveBeenCalledWith(CLIENT_ID, FEATURE_SCOPES.mailReadWrite);
  });

  it("ApplyCategories_WhenScopeNotYetConsented_ThrowsNeedsPermissionError", async () => {
    vi.mocked(ensureGraphToken).mockResolvedValue(null);
    global.fetch = vi.fn();
    await expect(adapter.applyCategories("gm1", ["Invoice"])).rejects.toThrow(
      /needs additional mailbox permission/i
    );
    expect(global.fetch).not.toHaveBeenCalled();
  });

  it("ListEmails_DoesNotRequestElevatedScope", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => makeGraphMessagesResponse([]),
    });
    await adapter.listEmails("today");
    // Read-only operations stay on the baseline connect-time token — they
    // never need to fetch an elevated scope.
    expect(ensureGraphToken).not.toHaveBeenCalled();
  });

  it("CreateFolder_WithNoParent_PostsToMailFoldersRoot", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ id: "new-folder-1", displayName: "Projects" }),
    });

    const folder = await adapter.createFolder("Projects");

    expect(folder).toEqual({ id: "new-folder-1", displayName: "Projects" });
    const [url, init] = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0] as [
      string,
      { method: string; body: string },
    ];
    expect(url).toContain("/me/mailFolders");
    expect(url).not.toContain("childFolders");
    expect(init.method).toBe("POST");
    expect(JSON.parse(init.body)).toEqual({ displayName: "Projects" });
  });

  it("CreateFolder_WithParentFolderId_PostsToChildFoldersEndpoint", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ id: "new-folder-2", displayName: "Sub" }),
    });

    const folder = await adapter.createFolder("Sub", "parent-1");

    expect(folder).toEqual({ id: "new-folder-2", displayName: "Sub" });
    const [url] = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0] as [string];
    expect(url).toContain("/me/mailFolders/parent-1/childFolders");
  });

  it("CreateFolder_RequestsMailReadWriteScopeOnDemand", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ id: "f1", displayName: "Projects" }),
    });
    await adapter.createFolder("Projects");
    expect(ensureGraphToken).toHaveBeenCalledWith(CLIENT_ID, FEATURE_SCOPES.mailReadWrite);
  });

  it("CreateFolder_WhenGraphReturnsError_ThrowsError", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 400, statusText: "Bad Request" });
    await expect(adapter.createFolder("Projects")).rejects.toThrow("Graph API error: Bad Request");
  });

  it("CreateFolder_WhenScopeNotYetConsented_ThrowsNeedsPermissionError", async () => {
    vi.mocked(ensureGraphToken).mockResolvedValue(null);
    global.fetch = vi.fn();
    await expect(adapter.createFolder("Projects")).rejects.toThrow(
      /needs additional mailbox permission/i
    );
    expect(global.fetch).not.toHaveBeenCalled();
  });

  it("DeleteFolder_SendsDeleteToMailFolderEndpoint", async () => {
    // Well-known folder lookups (guardrail) return no id → nothing protected.
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({}) });

    await adapter.deleteFolder("folder1");

    const calls = (global.fetch as ReturnType<typeof vi.fn>).mock.calls as Array<
      [string, { method: string }]
    >;
    const deleteCall = calls.find(([, init]) => init?.method === "DELETE");
    expect(deleteCall).toBeDefined();
    expect(deleteCall?.[0]).toContain("/me/mailFolders/folder1");
  });

  it("DeleteFolder_WhenTargetIsSystemFolder_RefusesWithoutDeleting", async () => {
    // The inbox well-known lookup resolves to the id we're asked to delete.
    global.fetch = vi.fn().mockImplementation((url: string) =>
      Promise.resolve({
        ok: true,
        json: async () => (url.includes("/mailFolders/inbox") ? { id: "inbox-id" } : {}),
      })
    );

    await expect(adapter.deleteFolder("inbox-id")).rejects.toThrow(/system folder/i);

    const deleteCalls = (global.fetch as ReturnType<typeof vi.fn>).mock.calls.filter(
      ([, init]) => (init as { method?: string })?.method === "DELETE"
    );
    expect(deleteCalls).toHaveLength(0);
  });

  it("DeleteFolder_RequestsMailReadWriteScopeOnDemand", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({}) });
    await adapter.deleteFolder("folder1");
    expect(ensureGraphToken).toHaveBeenCalledWith(CLIENT_ID, FEATURE_SCOPES.mailReadWrite);
  });

  it("DeleteFolder_WhenGraphReturnsError_ThrowsError", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 404, statusText: "Not Found" });
    await expect(adapter.deleteFolder("folder1")).rejects.toThrow("Graph API error: Not Found");
  });

  it("DeleteFolder_WhenScopeNotYetConsented_ThrowsNeedsPermissionError", async () => {
    vi.mocked(ensureGraphToken).mockResolvedValue(null);
    global.fetch = vi.fn();
    await expect(adapter.deleteFolder("folder1")).rejects.toThrow(
      /needs additional mailbox permission/i
    );
    expect(global.fetch).not.toHaveBeenCalled();
  });

  it("DeleteEmail_MovesMessageToDeletedItemsAndNeverHardDeletes", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({}) });

    await adapter.deleteEmail("msg1");

    const [url, init] = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0] as [
      string,
      { method: string; body?: string },
    ];
    // GUARDRAIL: move to Deleted Items, never DELETE / permanentDelete.
    expect(url).toContain("/me/messages/msg1/move");
    expect(url).not.toContain("permanentDelete");
    expect(init.method).toBe("POST");
    expect(JSON.parse(init.body ?? "{}")).toEqual({ destinationId: "deleteditems" });
  });

  it("DeleteEmail_RequestsMailReadWriteScopeOnDemand", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({}) });
    await adapter.deleteEmail("msg1");
    expect(ensureGraphToken).toHaveBeenCalledWith(CLIENT_ID, FEATURE_SCOPES.mailReadWrite);
  });

  it("DeleteEmail_WhenGraphReturnsError_ThrowsError", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 404, statusText: "Not Found" });
    await expect(adapter.deleteEmail("msg1")).rejects.toThrow("Graph API error: Not Found");
  });

  it("DeleteEmail_WhenScopeNotYetConsented_ThrowsNeedsPermissionError", async () => {
    vi.mocked(ensureGraphToken).mockResolvedValue(null);
    global.fetch = vi.fn();
    await expect(adapter.deleteEmail("msg1")).rejects.toThrow(
      /needs additional mailbox permission/i
    );
    expect(global.fetch).not.toHaveBeenCalled();
  });

  // ── Labels (masterCategories) ──────────────────────────────────────────────

  it("ListLabels_CallsMasterCategoriesEndpointAndReturnsLabels", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({
        value: [
          { id: "cat1", displayName: "Invoice", color: "preset0" },
          { id: "cat2", displayName: "Finance", color: "preset1" },
        ],
      }),
    });

    const labels = await adapter.listLabels();

    expect(labels).toEqual([
      { id: "cat1", displayName: "Invoice", color: "preset0" },
      { id: "cat2", displayName: "Finance", color: "preset1" },
    ]);
    const url = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0][0] as string;
    expect(url).toContain("/me/outlook/masterCategories");
  });

  it("ListLabels_RequestsMailboxSettingsReadWriteScopeOnDemand", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ value: [] }) });
    await adapter.listLabels();
    expect(ensureGraphToken).toHaveBeenCalledWith(CLIENT_ID, FEATURE_SCOPES.mailboxSettingsReadWrite);
  });

  it("ListLabels_WhenScopeNotYetConsented_ThrowsNeedsPermissionError", async () => {
    vi.mocked(ensureGraphToken).mockResolvedValue(null);
    global.fetch = vi.fn();
    await expect(adapter.listLabels()).rejects.toThrow(/needs additional mailbox permission/i);
    expect(global.fetch).not.toHaveBeenCalled();
  });

  it("CreateLabel_PostsDisplayNameAndDefaultColor", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ id: "cat9", displayName: "Projects", color: "preset0" }),
    });

    const label = await adapter.createLabel("Projects");

    expect(label).toEqual({ id: "cat9", displayName: "Projects", color: "preset0" });
    const [url, init] = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0] as [
      string,
      { method: string; body: string },
    ];
    expect(url).toContain("/me/outlook/masterCategories");
    expect(init.method).toBe("POST");
    expect(JSON.parse(init.body)).toEqual({ displayName: "Projects", color: "preset0" });
  });

  it("CreateLabel_WithColor_PostsGivenColor", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ id: "cat9", displayName: "Projects", color: "preset5" }),
    });

    await adapter.createLabel("Projects", "preset5");

    const [, init] = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0] as [
      string,
      { body: string },
    ];
    expect(JSON.parse(init.body)).toEqual({ displayName: "Projects", color: "preset5" });
  });

  it("ApplyLabel_MergesWithExistingCategoriesAndPatches", async () => {
    const fetchMock = vi
      .fn()
      .mockResolvedValueOnce({ ok: true, json: async () => ({ categories: ["Existing"] }) })
      .mockResolvedValueOnce({ ok: true, json: async () => ({}) });
    global.fetch = fetchMock;

    await adapter.applyLabel("msg1", ["Invoice"]);

    const [getUrl] = fetchMock.mock.calls[0] as [string];
    expect(getUrl).toContain("/me/messages/msg1");
    expect(getUrl).toContain("categories");
    const [patchUrl, patchInit] = fetchMock.mock.calls[1] as [string, { method: string; body: string }];
    expect(patchUrl).toContain("/me/messages/msg1");
    expect(patchInit.method).toBe("PATCH");
    expect(JSON.parse(patchInit.body)).toEqual({ categories: ["Existing", "Invoice"] });
  });

  it("ApplyLabel_RequestsMailReadWriteScopeOnDemand", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ categories: [] }) });
    await adapter.applyLabel("msg1", ["Invoice"]);
    expect(ensureGraphToken).toHaveBeenCalledWith(CLIENT_ID, FEATURE_SCOPES.mailReadWrite);
  });

  it("RemoveLabel_SubtractsFromExistingCategoriesAndPatches", async () => {
    const fetchMock = vi
      .fn()
      .mockResolvedValueOnce({
        ok: true,
        json: async () => ({ categories: ["Invoice", "Finance", "Keep"] }),
      })
      .mockResolvedValueOnce({ ok: true, json: async () => ({}) });
    global.fetch = fetchMock;

    await adapter.removeLabel("msg1", ["Invoice", "Finance"]);

    const [patchUrl, patchInit] = fetchMock.mock.calls[1] as [string, { method: string; body: string }];
    expect(patchUrl).toContain("/me/messages/msg1");
    expect(patchInit.method).toBe("PATCH");
    expect(JSON.parse(patchInit.body)).toEqual({ categories: ["Keep"] });
  });

  // ── Retention labels (Purview) ─────────────────────────────────────────────

  it("ListRetentionLabels_CallsSecurityEndpointAndReturnsLabels", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({
        value: [
          { id: "ret1", displayName: "Keep 7 years", extra: "ignored" },
          { id: "ret2", displayName: "Delete after 1 year" },
        ],
      }),
    });

    const labels = await adapter.listRetentionLabels();

    expect(labels).toEqual([
      { id: "ret1", displayName: "Keep 7 years" },
      { id: "ret2", displayName: "Delete after 1 year" },
    ]);
    const url = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0][0] as string;
    expect(url).toContain("/security/labels/retentionLabels");
  });

  it("ListRetentionLabels_RequestsLeastPrivilegeRecordsManagementReadScopeOnDemand", async () => {
    // M2: listing is read-only — it must request RecordsManagement.Read.All,
    // never the read-write scope (least privilege, and shrinks the
    // admin-consent surface feeding I1).
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ value: [] }) });
    await adapter.listRetentionLabels();
    expect(ensureGraphToken).toHaveBeenCalledWith(CLIENT_ID, FEATURE_SCOPES.recordsManagementReadAll);
  });

  it("ListRetentionLabels_WhenScopeNotYetConsented_ThrowsNeedsPermissionError", async () => {
    vi.mocked(ensureGraphToken).mockResolvedValue(null);
    global.fetch = vi.fn();
    await expect(adapter.listRetentionLabels()).rejects.toThrow(
      /needs additional mailbox permission/i
    );
    expect(global.fetch).not.toHaveBeenCalled();
  });

  it("ListRetentionLabels_WhenGraphReturnsForbidden_ThrowsNotAvailableMessage", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 403, statusText: "Forbidden" });
    await expect(adapter.listRetentionLabels()).rejects.toThrow(/aren't available/i);
  });

  it("ApplyRetentionLabel_PatchesMessageWithPolicyTagExtendedProperty", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({}) });

    // Valid GUID label id (from listRetentionLabels).
    await adapter.applyRetentionLabel("msg1", "00112233-4455-6677-8899-aabbccddeeff");

    const [url, init] = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0] as [
      string,
      { method: string; body: string },
    ];
    expect(url).toContain("/me/messages/msg1");
    expect(init.method).toBe("PATCH");
    const body = JSON.parse(init.body);
    expect(body.singleValueExtendedProperties[0].id).toBe("Binary 0x3019");
    expect(typeof body.singleValueExtendedProperties[0].value).toBe("string");
  });

  it("ApplyRetentionLabel_RequestsBothRecordsManagementAndMailReadWriteScopes", async () => {
    // M1: the PATCH is a mailbox write (singleValueExtendedProperties), which
    // needs Mail.ReadWrite in addition to the records-management scope —
    // acquiring only the records-management scope always 403s the write even
    // in a tenant that would otherwise accept the PolicyTag.
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({}) });
    await adapter.applyRetentionLabel("msg1", "00112233-4455-6677-8899-aabbccddeeff");
    expect(ensureGraphToken).toHaveBeenCalledWith(CLIENT_ID, [
      ...FEATURE_SCOPES.recordsManagementReadWriteAll,
      ...FEATURE_SCOPES.mailReadWrite,
    ]);
  });

  it("ApplyRetentionLabel_WhenGraphRejects_ThrowsNotAvailableMessage", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 400, statusText: "Bad Request" });
    await expect(
      adapter.applyRetentionLabel("msg1", "00112233-4455-6677-8899-aabbccddeeff")
    ).rejects.toThrow(/aren't available/i);
  });

  it("ApplyRetentionLabel_WithNonGuidLabel_DegradesGracefullyToNotAvailableMessage", async () => {
    // M4: guidToPolicyTagBase64's validation error must be routed through the
    // same graceful-degradation wrapper (retentionUnavailable) as every other
    // failure path here, not thrown raw — a non-GUID id from the model must
    // read as consistently "not available", never a bare "must be a GUID"
    // protocol-shaped message.
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({}) });
    await expect(adapter.applyRetentionLabel("msg1", "not-a-guid")).rejects.toThrow(
      /aren't available/i
    );
    expect(global.fetch).not.toHaveBeenCalled();
  });

  it("GetSensitivityLabel_ParsesMsipLabelsHeader", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({
        internetMessageHeaders: [
          { name: "X-Something-Else", value: "irrelevant" },
          {
            name: "msip_labels",
            value:
              "MSIP_Label_f42aa342-8706-4288-bd11-ebb85995028c_Enabled=true;" +
              "MSIP_Label_f42aa342-8706-4288-bd11-ebb85995028c_Name=Confidential;" +
              "MSIP_Label_f42aa342-8706-4288-bd11-ebb85995028c_ContentBits=0",
          },
        ],
      }),
    });

    const label = await adapter.getSensitivityLabel("msg1");

    expect(label).toBe("Confidential");
    const url = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0][0] as string;
    expect(url).toContain("/me/messages/msg1");
    expect(url).toContain("internetMessageHeaders");
  });

  it("GetSensitivityLabel_NoMsipHeader_ReturnsNull", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({ internetMessageHeaders: [{ name: "Subject", value: "Hi" }] }),
    });
    await expect(adapter.getSensitivityLabel("msg1")).resolves.toBeNull();
  });

  it("GetSensitivityLabel_NoHeadersAtAll_ReturnsNull", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({}) });
    await expect(adapter.getSensitivityLabel("msg1")).resolves.toBeNull();
  });

  it("GetSensitivityLabel_UnparsableHeaderValue_ReturnsNull", async () => {
    global.fetch = vi.fn().mockResolvedValue({
      ok: true,
      json: async () => ({
        internetMessageHeaders: [{ name: "msip_labels", value: "garbage-no-name-field" }],
      }),
    });
    await expect(adapter.getSensitivityLabel("msg1")).resolves.toBeNull();
  });

  it("GetSensitivityLabel_OnFetchFailure_DegradesToNullNeverThrows", async () => {
    global.fetch = vi.fn().mockRejectedValue(new Error("network down"));
    await expect(adapter.getSensitivityLabel("msg1")).resolves.toBeNull();
  });

  it("GetSensitivityLabel_OnNonOkResponse_DegradesToNullNeverThrows", async () => {
    global.fetch = vi.fn().mockResolvedValue({ ok: false, status: 403, statusText: "Forbidden" });
    await expect(adapter.getSensitivityLabel("msg1")).resolves.toBeNull();
  });

  it("GetSensitivityLabel_UsesBaselineTokenNoElevation", async () => {
    // Reading internetMessageHeaders stays within Mail.Read (baseline) — no
    // elevated consent prompt, unlike labels/retention labels.
    global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({}) });
    await adapter.getSensitivityLabel("msg1");
    expect(ensureGraphToken).not.toHaveBeenCalled();
    const [, init] = (global.fetch as ReturnType<typeof vi.fn>).mock.calls[0] as [
      string,
      { headers: Record<string, string> },
    ];
    expect(init.headers.Authorization).toBe(TOKEN);
  });

  it("GetSensitivityLabel_WhenFetchHangs_TimesOutAndDegradesToNull", async () => {
    // A stuck request (e.g. flaky corporate network) must never hang the
    // classification gate indefinitely — it degrades to "unknown" like any
    // other read failure once the bounded timeout fires.
    vi.useFakeTimers();
    try {
      global.fetch = vi.fn().mockImplementation((_url: string, init: { signal?: AbortSignal }) => {
        return new Promise((_resolve, reject) => {
          init.signal?.addEventListener("abort", () => {
            const err = new Error("The operation was aborted");
            err.name = "AbortError";
            reject(err);
          });
        });
      });

      const resultPromise = adapter.getSensitivityLabel("msg1");
      await vi.advanceTimersByTimeAsync(5000);

      await expect(resultPromise).resolves.toBeNull();
    } finally {
      vi.useRealTimers();
    }
  });

  describe("Microsoft To Do sync", () => {
    it("CreateRemoteTask_WhenListDoesNotExist_CreatesListThenTask", async () => {
      global.fetch = vi
        .fn()
        .mockResolvedValueOnce({ ok: true, json: async () => ({ value: [] }) })
        .mockResolvedValueOnce({ ok: true, json: async () => ({ id: "list-1" }) })
        .mockResolvedValueOnce({ ok: true, json: async () => ({ id: "task-1" }) });

      const id = await adapter.createRemoteTask("Follow up", "2026-07-10");

      expect(id).toBe("task-1");
      const calls = (global.fetch as ReturnType<typeof vi.fn>).mock.calls;
      expect(calls[0][0]).toContain("/me/todo/lists");
      expect((calls[1][1] as { method: string }).method).toBe("POST");
      expect(JSON.parse((calls[1][1] as { body: string }).body)).toEqual({
        displayName: "AI Assistant",
      });
      expect(calls[2][0]).toContain("/me/todo/lists/list-1/tasks");
      const taskBody = JSON.parse((calls[2][1] as { body: string }).body);
      expect(taskBody.title).toBe("Follow up");
      expect(taskBody.status).toBe("notStarted");
      expect(taskBody.dueDateTime.dateTime).toBe("2026-07-10T00:00:00");
    });

    it("CreateRemoteTask_WhenListAlreadyExists_ReusesItWithoutCreating", async () => {
      global.fetch = vi
        .fn()
        .mockResolvedValueOnce({
          ok: true,
          json: async () => ({ value: [{ id: "list-1", displayName: "AI Assistant" }] }),
        })
        .mockResolvedValueOnce({ ok: true, json: async () => ({ id: "task-1" }) });

      await adapter.createRemoteTask("Follow up");

      const calls = (global.fetch as ReturnType<typeof vi.fn>).mock.calls;
      expect(calls).toHaveLength(2);
      expect(calls[1][0]).toContain("/me/todo/lists/list-1/tasks");
    });

    it("CreateRemoteTask_CalledTwice_ResolvesListOnlyOnce", async () => {
      global.fetch = vi
        .fn()
        .mockResolvedValueOnce({
          ok: true,
          json: async () => ({ value: [{ id: "list-1", displayName: "AI Assistant" }] }),
        })
        .mockResolvedValue({ ok: true, json: async () => ({ id: "task-1" }) });

      await adapter.createRemoteTask("First");
      await adapter.createRemoteTask("Second");

      const listCalls = (global.fetch as ReturnType<typeof vi.fn>).mock.calls.filter((c) =>
        (c[0] as string).endsWith("/me/todo/lists")
      );
      expect(listCalls).toHaveLength(1);
    });

    it("CreateRemoteTask_WithoutDueDate_OmitsDueDateTime", async () => {
      global.fetch = vi
        .fn()
        .mockResolvedValueOnce({
          ok: true,
          json: async () => ({ value: [{ id: "list-1", displayName: "AI Assistant" }] }),
        })
        .mockResolvedValueOnce({ ok: true, json: async () => ({ id: "task-1" }) });

      await adapter.createRemoteTask("No due date");

      const calls = (global.fetch as ReturnType<typeof vi.fn>).mock.calls;
      const taskBody = JSON.parse((calls[1][1] as { body: string }).body);
      expect(taskBody.dueDateTime).toBeUndefined();
    });

    it("UpdateRemoteTask_SendsStatusCompletedWhenDoneTrue", async () => {
      global.fetch = vi
        .fn()
        .mockResolvedValueOnce({
          ok: true,
          json: async () => ({ value: [{ id: "list-1", displayName: "AI Assistant" }] }),
        })
        .mockResolvedValueOnce({ ok: true, json: async () => ({}) });

      await adapter.updateRemoteTask("task-1", { title: "x", done: true });

      const calls = (global.fetch as ReturnType<typeof vi.fn>).mock.calls;
      expect(calls[1][0]).toContain("/me/todo/lists/list-1/tasks/task-1");
      expect((calls[1][1] as { method: string }).method).toBe("PATCH");
      const body = JSON.parse((calls[1][1] as { body: string }).body);
      expect(body.status).toBe("completed");
    });

    it("UpdateRemoteTask_SendsStatusNotStartedWhenDoneFalse", async () => {
      global.fetch = vi
        .fn()
        .mockResolvedValueOnce({
          ok: true,
          json: async () => ({ value: [{ id: "list-1", displayName: "AI Assistant" }] }),
        })
        .mockResolvedValueOnce({ ok: true, json: async () => ({}) });

      await adapter.updateRemoteTask("task-1", { title: "x", done: false });

      const body = JSON.parse(
        ((global.fetch as ReturnType<typeof vi.fn>).mock.calls[1][1] as { body: string }).body
      );
      expect(body.status).toBe("notStarted");
    });

    it("UpdateRemoteTask_WithDueDateCleared_SendsExplicitNull", async () => {
      global.fetch = vi
        .fn()
        .mockResolvedValueOnce({
          ok: true,
          json: async () => ({ value: [{ id: "list-1", displayName: "AI Assistant" }] }),
        })
        .mockResolvedValueOnce({ ok: true, json: async () => ({}) });

      await adapter.updateRemoteTask("task-1", { title: "x", done: false });

      const body = JSON.parse(
        ((global.fetch as ReturnType<typeof vi.fn>).mock.calls[1][1] as { body: string }).body
      );
      expect(body.dueDateTime).toBeNull();
    });

    it("DeleteRemoteTask_CallsDeleteOnCorrectPath", async () => {
      global.fetch = vi
        .fn()
        .mockResolvedValueOnce({
          ok: true,
          json: async () => ({ value: [{ id: "list-1", displayName: "AI Assistant" }] }),
        })
        .mockResolvedValueOnce({ ok: true, json: async () => ({}) });

      await adapter.deleteRemoteTask("task-1");

      const calls = (global.fetch as ReturnType<typeof vi.fn>).mock.calls;
      expect(calls[1][0]).toContain("/me/todo/lists/list-1/tasks/task-1");
      expect((calls[1][1] as { method: string }).method).toBe("DELETE");
    });

    it("CreateRemoteTask_RequestsTasksReadWriteScope", async () => {
      global.fetch = vi.fn().mockResolvedValue({ ok: true, json: async () => ({ value: [] }) });
      global.fetch = vi
        .fn()
        .mockResolvedValueOnce({
          ok: true,
          json: async () => ({ value: [{ id: "list-1", displayName: "AI Assistant" }] }),
        })
        .mockResolvedValueOnce({ ok: true, json: async () => ({ id: "task-1" }) });

      await adapter.createRemoteTask("x");

      expect(ensureGraphToken).toHaveBeenCalledWith(CLIENT_ID, FEATURE_SCOPES.tasksReadWrite);
    });

    it("CreateRemoteTask_WhenScopeNotYetConsented_ThrowsGraphConsentRequiredError", async () => {
      vi.mocked(ensureGraphToken).mockResolvedValue(null);
      global.fetch = vi.fn();
      await expect(adapter.createRemoteTask("x")).rejects.toBeInstanceOf(
        GraphConsentRequiredError
      );
      expect(global.fetch).not.toHaveBeenCalled();
    });
  });
});

describe("UnavailableMailboxAdapter", () => {
  it("ListEmails_WhenAccountNotConnected_ThrowsConnectMessage", async () => {
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    await expect(adapter.listEmails("unread")).rejects.toThrow(/connect/i);
  });

  it("DraftNewEmail_WhenAccountNotConnected_StillOpensComposeViaOfficeJs", async () => {
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    await adapter.draftNewEmail("to@example.com", "Subject", "Body");
    expect(Office.context.mailbox.displayNewMessageForm).toHaveBeenCalled();
  });

  it("ListCalendarEvents_WhenAccountNotConnected_ThrowsConnectMessage", async () => {
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    await expect(adapter.listCalendarEvents("2026-07-01", "2026-07-08")).rejects.toThrow(
      /connect/i
    );
  });

  it("CreateEvent_WhenAccountNotConnected_ThrowsConnectMessage", async () => {
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    await expect(
      adapter.createEvent({
        subject: "Sync",
        start: "2026-07-21T14:00:00",
        end: "2026-07-21T14:30:00",
      })
    ).rejects.toThrow(/connect/i);
  });

  it("RespondToEvent_WhenAccountNotConnected_ThrowsConnectMessage", async () => {
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    await expect(adapter.respondToEvent("evt1", "accept")).rejects.toThrow(/connect/i);
  });

  it("GetSensitivityLabel_WhenAccountNotConnected_ReturnsNullNeverThrows", async () => {
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    await expect(adapter.getSensitivityLabel("msg1")).resolves.toBeNull();
  });

  it("ListFolders_WhenAccountNotConnected_ThrowsConnectMessage", async () => {
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    await expect(adapter.listFolders()).rejects.toThrow(/connect/i);
  });

  it("MoveEmail_WhenAccountNotConnected_ThrowsConnectMessage", async () => {
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    await expect(adapter.moveEmail("msg1", "folder1")).rejects.toThrow(/connect/i);
  });

  it("CreateFolder_WhenAccountNotConnected_ThrowsConnectMessage", async () => {
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    await expect(adapter.createFolder("Projects")).rejects.toThrow(/connect/i);
  });

  it("DeleteFolder_WhenAccountNotConnected_ThrowsConnectMessage", async () => {
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    await expect(adapter.deleteFolder("folder1")).rejects.toThrow(/connect/i);
  });

  it("DeleteEmail_WhenAccountNotConnected_ThrowsConnectMessage", async () => {
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    await expect(adapter.deleteEmail("msg1")).rejects.toThrow(/connect/i);
  });

  it("ApplyCategories_WhenAccountNotConnected_StillAppliesViaOfficeJsForCurrentItem", async () => {
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    vi.mocked(Office.context.mailbox.item.categories.addAsync).mockImplementation(
      (_cats: string[], cb: (r: { status: string }) => void) => cb({ status: "succeeded" })
    );
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    await adapter.applyCategories("msg1", ["Invoice"]);
    expect(Office.context.mailbox.item.categories.addAsync).toHaveBeenCalled();
  });

  it("ListLabels_WhenAccountNotConnected_ThrowsConnectMessage", async () => {
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    await expect(adapter.listLabels()).rejects.toThrow(/connect/i);
  });

  it("ListRetentionLabels_WhenAccountNotConnected_ThrowsConnectMessage", async () => {
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    await expect(adapter.listRetentionLabels()).rejects.toThrow(/connect/i);
  });

  it("ApplyRetentionLabel_WhenAccountNotConnected_ThrowsConnectMessage", async () => {
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    await expect(adapter.applyRetentionLabel("msg1", "ret1")).rejects.toThrow(/connect/i);
  });

  it("CreateRemoteTask_WhenAccountNotConnected_ThrowsConnectMessage", async () => {
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    await expect(adapter.createRemoteTask("x")).rejects.toThrow(/connect/i);
  });

  it("UpdateRemoteTask_WhenAccountNotConnected_ThrowsConnectMessage", async () => {
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    await expect(
      adapter.updateRemoteTask("task-1", { title: "x", done: false })
    ).rejects.toThrow(/connect/i);
  });

  it("DeleteRemoteTask_WhenAccountNotConnected_ThrowsConnectMessage", async () => {
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: "client-123" });
    await expect(adapter.deleteRemoteTask("task-1")).rejects.toThrow(/connect/i);
  });
});

describe("reconnectGraphAdapter", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    configMock.GRAPH_CLIENT_ID = "";
  });

  it("ReconnectGraphAdapter_SwitchAccount_UsesSelectAccountPromptAndBaselineScopes", async () => {
    vi.mocked(getGraphTokenInteractive).mockResolvedValue("fresh-token");
    const adapter = await reconnectGraphAdapter(
      { ...BASE_SETTINGS, graphClientId: "cid" },
      "switch_account"
    );
    expect(adapter.type).toBe("graph");
    expect(getGraphTokenInteractive).toHaveBeenCalledWith(
      "cid",
      ["Mail.Read", "User.Read"],
      "select_account"
    );
  });

  it("ReconnectGraphAdapter_ExpandPermissions_UsesConsentPromptAndWriteScopes", async () => {
    vi.mocked(getGraphTokenInteractive).mockResolvedValue("fresh-token");
    await reconnectGraphAdapter({ ...BASE_SETTINGS, graphClientId: "cid" }, "expand_permissions");
    expect(getGraphTokenInteractive).toHaveBeenCalledWith(
      "cid",
      ["Mail.Read", "User.Read", "Mail.ReadWrite", "MailboxSettings.ReadWrite"],
      "consent"
    );
  });

  it("ReconnectGraphAdapter_WhenTokenNull_ReturnsUnavailable", async () => {
    vi.mocked(getGraphTokenInteractive).mockResolvedValue(null);
    const adapter = await reconnectGraphAdapter(
      { ...BASE_SETTINGS, graphClientId: "cid" },
      "switch_account"
    );
    expect(adapter.type).toBe("unavailable");
  });
});

describe("getConnectedAccountName", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    configMock.GRAPH_CLIENT_ID = "";
  });

  it("GetConnectedAccountName_DelegatesToAuthWithResolvedClientId", async () => {
    vi.mocked(getActiveGraphAccountName).mockResolvedValue("user@corp.com");
    const name = await getConnectedAccountName({ ...BASE_SETTINGS, graphClientId: "cid" });
    expect(name).toBe("user@corp.com");
    expect(getActiveGraphAccountName).toHaveBeenCalledWith("cid");
  });
});

describe("disconnectGraphAdapter", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    configMock.GRAPH_CLIENT_ID = "";
  });

  it("DisconnectGraphAdapter_ClearsAuthAndReturnsUnavailable", async () => {
    const adapter = await disconnectGraphAdapter({ ...BASE_SETTINGS, graphClientId: "cid" });
    expect(adapter.type).toBe("unavailable");
    expect(disconnectGraph).toHaveBeenCalledWith("cid");
  });
});
