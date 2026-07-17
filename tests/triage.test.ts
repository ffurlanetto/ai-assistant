import { describe, it, expect, vi, beforeEach } from "vitest";
import {
  classifyEmail,
  runTriage,
  applyProposals,
  confirmBatchAction,
} from "../src/taskpane/triage";
import type { TriageProposal } from "../src/taskpane/triage";
import type { Rule } from "../src/taskpane/triage-rules";
import type { MailboxAdapter, EmailSummary } from "../src/taskpane/mailbox-adapter";
import type { AddinSettings } from "../src/taskpane/settings";
import { BlockedByClassificationError } from "../src/taskpane/data-classification";

vi.mock("../src/taskpane/ai-client", () => ({
  sendChat: vi.fn(),
}));

import { sendChat } from "../src/taskpane/ai-client";

const SETTINGS: AddinSettings = {
  baseUrl: "https://api.openai.com/v1",
  apiKey: "sk-test",
  model: "gpt-4o-mini",
  graphClientId: "",
};

const INVOICE_RULE: Rule = {
  id: "rule-invoice",
  name: "Vendor invoices",
  when: "Email is a vendor invoice or billing statement",
  action: { folder: "Finance", categories: ["Invoice"] },
};

const NEWSLETTER_RULE: Rule = {
  id: "rule-newsletter",
  name: "Newsletters",
  when: "Email is a marketing newsletter",
  action: { categories: ["Newsletter"] },
};

const EMAIL: EmailSummary = {
  id: "msg1",
  subject: "Invoice #4471 from Acme Corp",
  from: "billing@acme.example",
  receivedAt: "2026-07-01T09:00:00Z",
  isRead: false,
  preview: "Please find attached your invoice.",
};

function makeMockAdapter(overrides: Partial<MailboxAdapter> = {}): MailboxAdapter {
  return {
    type: "graph",
    listEmails: vi.fn().mockResolvedValue([]),
    searchEmails: vi.fn().mockResolvedValue([]),
    getEmailBody: vi.fn().mockResolvedValue(""),
    draftNewEmail: vi.fn().mockResolvedValue(undefined),
    replyToEmail: vi.fn().mockResolvedValue(undefined),
    listCalendarEvents: vi.fn().mockResolvedValue([]),
    listFolders: vi.fn().mockResolvedValue([{ id: "folder-finance", displayName: "Finance" }]),
    moveEmail: vi.fn().mockResolvedValue(undefined),
    applyCategories: vi.fn().mockResolvedValue(undefined),
    getSensitivityLabel: vi.fn().mockResolvedValue(null),
    ...overrides,
  };
}

describe("classifyEmail", () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it("ClassifyEmail_WithNoRules_ReturnsNullWithoutCallingLlm", async () => {
    const result = await classifyEmail(EMAIL, [], SETTINGS);
    expect(result).toBeNull();
    expect(sendChat).not.toHaveBeenCalled();
  });

  it("ClassifyEmail_WhenLlmMatchesARule_ReturnsRulesOwnAction", async () => {
    vi.mocked(sendChat).mockResolvedValue({
      content: JSON.stringify({ ruleId: "rule-invoice" }),
      tool_calls: null,
    });

    const result = await classifyEmail(EMAIL, [INVOICE_RULE, NEWSLETTER_RULE], SETTINGS);

    expect(result).toEqual({ ruleId: "rule-invoice", folder: "Finance", categories: ["Invoice"] });
  });

  it("ClassifyEmail_WhenLlmFindsNoMatch_ReturnsNull", async () => {
    vi.mocked(sendChat).mockResolvedValue({
      content: JSON.stringify({ ruleId: null }),
      tool_calls: null,
    });

    const result = await classifyEmail(EMAIL, [INVOICE_RULE], SETTINGS);

    expect(result).toBeNull();
  });

  it("ClassifyEmail_WithJsonWrappedInCodeFence_ParsesCorrectly", async () => {
    vi.mocked(sendChat).mockResolvedValue({
      content: "```json\n" + JSON.stringify({ ruleId: "rule-invoice" }) + "\n```",
      tool_calls: null,
    });

    const result = await classifyEmail(EMAIL, [INVOICE_RULE], SETTINGS);

    expect(result?.ruleId).toBe("rule-invoice");
  });

  it("ClassifyEmail_WithInvalidJson_ThrowsClearError", async () => {
    vi.mocked(sendChat).mockResolvedValue({ content: "Sorry, I cannot help.", tool_calls: null });

    await expect(classifyEmail(EMAIL, [INVOICE_RULE], SETTINGS)).rejects.toThrow(
      /could not parse the triage classification/i
    );
  });

  it("ClassifyEmail_WithMissingRuleIdField_ThrowsClearError", async () => {
    vi.mocked(sendChat).mockResolvedValue({
      content: JSON.stringify({ foo: "bar" }),
      tool_calls: null,
    });

    await expect(classifyEmail(EMAIL, [INVOICE_RULE], SETTINGS)).rejects.toThrow(
      /could not parse the triage classification/i
    );
  });

  it("ClassifyEmail_WhenModelHallucinatesUnknownRuleId_ReturnsNullRatherThanTrustingIt", async () => {
    vi.mocked(sendChat).mockResolvedValue({
      content: JSON.stringify({ ruleId: "rule-does-not-exist" }),
      tool_calls: null,
    });

    const result = await classifyEmail(EMAIL, [INVOICE_RULE], SETTINGS);

    expect(result).toBeNull();
  });

  it("ClassifyEmail_IgnoresModelSuppliedFolderAndCategories_UsesRuleActionOnly", async () => {
    // Even if a malicious/confused model response includes its own folder/categories,
    // only the matched rule's own action fields must ever be used.
    vi.mocked(sendChat).mockResolvedValue({
      content: JSON.stringify({
        ruleId: "rule-invoice",
        folder: "Attacker Controlled Folder",
        categories: ["Malicious"],
      }),
      tool_calls: null,
    });

    const result = await classifyEmail(EMAIL, [INVOICE_RULE], SETTINGS);

    expect(result).toEqual({ ruleId: "rule-invoice", folder: "Finance", categories: ["Invoice"] });
  });
});

describe("runTriage", () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it("RunTriage_InReviewMode_ReturnsProposalsWithoutApplyingAnything", async () => {
    vi.mocked(sendChat).mockResolvedValue({
      content: JSON.stringify({ ruleId: "rule-invoice" }),
      tool_calls: null,
    });
    const adapter = makeMockAdapter();

    const result = await runTriage([EMAIL], [INVOICE_RULE], SETTINGS, adapter, {
      autoApply: false,
    });

    expect(result.proposals).toHaveLength(1);
    expect(result.proposals[0]).toMatchObject({
      itemId: "msg1",
      ruleId: "rule-invoice",
      ruleName: "Vendor invoices",
      folder: "Finance",
      categories: ["Invoice"],
    });
    expect(result.applied).toEqual([]);
    expect(adapter.moveEmail).not.toHaveBeenCalled();
    expect(adapter.applyCategories).not.toHaveBeenCalled();
  });

  it("RunTriage_WithAutoApply_AppliesCategoriesAndMove", async () => {
    vi.mocked(sendChat).mockResolvedValue({
      content: JSON.stringify({ ruleId: "rule-invoice" }),
      tool_calls: null,
    });
    const adapter = makeMockAdapter();

    const result = await runTriage([EMAIL], [INVOICE_RULE], SETTINGS, adapter, {
      autoApply: true,
    });

    expect(adapter.applyCategories).toHaveBeenCalledWith("msg1", ["Invoice"]);
    expect(adapter.listFolders).toHaveBeenCalled();
    expect(adapter.moveEmail).toHaveBeenCalledWith("msg1", "folder-finance");
    expect(result.applied).toHaveLength(1);
  });

  it("RunTriage_WithAutoApply_AppliesWithoutConfirmationDialog", async () => {
    vi.mocked(sendChat).mockResolvedValue({
      content: JSON.stringify({ ruleId: "rule-invoice" }),
      tool_calls: null,
    });
    const adapter = makeMockAdapter();

    const result = await runTriage([EMAIL], [INVOICE_RULE], SETTINGS, adapter, {
      autoApply: true,
    });

    // Move/categorize are non-destructive: no confirmation dialog is shown.
    expect(Office.context.ui.displayDialogAsync).not.toHaveBeenCalled();
    expect(adapter.moveEmail).toHaveBeenCalledWith("msg1", "folder-finance");
    expect(result.applied).toHaveLength(1);
  });

  it("RunTriage_WithNoMatchingRule_ReturnsEmptyProposals", async () => {
    vi.mocked(sendChat).mockResolvedValue({
      content: JSON.stringify({ ruleId: null }),
      tool_calls: null,
    });
    const adapter = makeMockAdapter();

    const result = await runTriage([EMAIL], [INVOICE_RULE], SETTINGS, adapter, {
      autoApply: true,
    });

    expect(result.proposals).toEqual([]);
    expect(adapter.moveEmail).not.toHaveBeenCalled();
    expect(adapter.applyCategories).not.toHaveBeenCalled();
  });

  it("RunTriage_WhenClassificationFailsForOneEmail_RecordsErrorAndContinuesBatch", async () => {
    const secondEmail: EmailSummary = { ...EMAIL, id: "msg2", subject: "Newsletter digest" };
    vi.mocked(sendChat)
      .mockResolvedValueOnce({ content: "not json", tool_calls: null })
      .mockResolvedValueOnce({
        content: JSON.stringify({ ruleId: "rule-invoice" }),
        tool_calls: null,
      });
    const adapter = makeMockAdapter();

    const result = await runTriage([EMAIL, secondEmail], [INVOICE_RULE], SETTINGS, adapter, {
      autoApply: false,
    });

    expect(result.errors).toHaveLength(1);
    expect(result.errors[0].itemId).toBe("msg1");
    expect(result.proposals).toHaveLength(1);
    expect(result.proposals[0].itemId).toBe("msg2");
  });

  it("RunTriage_WhenMoveFailsForOneProposal_RecordsErrorButKeepsOthersApplied", async () => {
    const secondEmail: EmailSummary = { ...EMAIL, id: "msg2", subject: "Another invoice" };
    vi.mocked(sendChat).mockResolvedValue({
      content: JSON.stringify({ ruleId: "rule-invoice" }),
      tool_calls: null,
    });
    const adapter = makeMockAdapter({
      moveEmail: vi
        .fn()
        .mockRejectedValueOnce(new Error("Graph API error: Not Found"))
        .mockResolvedValueOnce(undefined),
    });

    const result = await runTriage([EMAIL, secondEmail], [INVOICE_RULE], SETTINGS, adapter, {
      autoApply: true,
    });

    expect(result.applied).toHaveLength(1);
    expect(result.applied[0].itemId).toBe("msg2");
    expect(result.errors).toHaveLength(1);
    expect(result.errors[0].itemId).toBe("msg1");
  });

  describe("classification gate (ADR-005)", () => {
    const FILTERED_SETTINGS: AddinSettings = { ...SETTINGS, purviewFilterEnabled: true };

    it("RunTriage_EmailWithBlockingLabel_RecordsErrorInsteadOfCallingLlm", async () => {
      const adapter = makeMockAdapter({
        getSensitivityLabel: vi.fn().mockResolvedValue("Secret"),
      });

      const result = await runTriage([EMAIL], [INVOICE_RULE], FILTERED_SETTINGS, adapter, {
        autoApply: false,
      });

      expect(sendChat).not.toHaveBeenCalled();
      expect(result.proposals).toEqual([]);
      expect(result.errors).toHaveLength(1);
      expect(result.errors[0].itemId).toBe("msg1");
      // The error message must be the generic, non-leaking one — never the
      // label name or the email content.
      expect(result.errors[0].message).not.toContain("Secret");
    });

    it("RunTriage_EmailWithNonBlockingLabel_StillClassifiesNormally", async () => {
      vi.mocked(sendChat).mockResolvedValue({
        content: JSON.stringify({ ruleId: "rule-invoice" }),
        tool_calls: null,
      });
      const adapter = makeMockAdapter({
        getSensitivityLabel: vi.fn().mockResolvedValue("Public"),
      });

      const result = await runTriage([EMAIL], [INVOICE_RULE], FILTERED_SETTINGS, adapter, {
        autoApply: false,
      });

      expect(result.proposals).toHaveLength(1);
      expect(result.errors).toEqual([]);
    });

    it("ClassifyEmail_DirectCall_LabelAtThreshold_ThrowsBlockedByClassificationError", async () => {
      const adapter = makeMockAdapter({
        getSensitivityLabel: vi.fn().mockResolvedValue("Secret"),
      });

      await expect(
        classifyEmail(EMAIL, [INVOICE_RULE], FILTERED_SETTINGS, adapter)
      ).rejects.toBeInstanceOf(BlockedByClassificationError);
    });
  });
});

describe("applyProposals", () => {
  const PROPOSAL: TriageProposal = {
    itemId: "msg1",
    subject: "Invoice #4471 from Acme Corp",
    ruleId: "rule-invoice",
    ruleName: "Vendor invoices",
    folder: "Finance",
    categories: ["Invoice"],
  };

  beforeEach(() => {
    vi.clearAllMocks();
  });

  it("ApplyProposals_WithEmptyList_ReturnsImmediately", async () => {
    const adapter = makeMockAdapter();

    const result = await applyProposals([], adapter);

    expect(result).toEqual({ applied: [], errors: [] });
    expect(adapter.moveEmail).not.toHaveBeenCalled();
    expect(adapter.applyCategories).not.toHaveBeenCalled();
  });

  it("ApplyProposals_WritesCategoriesAndMovesEmail", async () => {
    const adapter = makeMockAdapter();

    const result = await applyProposals([PROPOSAL], adapter);

    expect(adapter.applyCategories).toHaveBeenCalledWith("msg1", ["Invoice"]);
    expect(adapter.moveEmail).toHaveBeenCalledWith("msg1", "folder-finance");
    expect(result.applied).toEqual([PROPOSAL]);
  });

  it("ApplyProposals_WritesWithoutConfirmationDialog", async () => {
    const adapter = makeMockAdapter();

    const result = await applyProposals([PROPOSAL], adapter);

    // Move/categorize are non-destructive: no confirmation dialog is shown.
    expect(Office.context.ui.displayDialogAsync).not.toHaveBeenCalled();
    expect(adapter.moveEmail).toHaveBeenCalledWith("msg1", "folder-finance");
    expect(result.applied).toEqual([PROPOSAL]);
  });
});

describe("confirmBatchAction", () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it("ConfirmBatchAction_WhenOpened_DoesNotRenderInsideIframe", async () => {
    vi.mocked(Office.context.ui.displayDialogAsync).mockImplementation(
      (
        _url: string,
        _opts: unknown,
        cb: (r: { status: string; error?: { code: number } }) => void
      ) => {
        cb({ status: "failed", error: { code: 12007 } });
      }
    );

    await confirmBatchAction("Apply triage to 1 email?");

    const [, options] = vi.mocked(Office.context.ui.displayDialogAsync).mock.calls[0];
    expect((options as { displayInIframe?: boolean }).displayInIframe).not.toBe(true);
  });

  it("ConfirmBatchAction_WhenDialogFailsToOpen_ResolvesFalse", async () => {
    vi.mocked(Office.context.ui.displayDialogAsync).mockImplementation(
      (
        _url: string,
        _opts: unknown,
        cb: (r: { status: string; error?: { code: number } }) => void
      ) => {
        cb({ status: "failed", error: { code: 12007 } });
      }
    );

    const confirmed = await confirmBatchAction("Apply triage to 1 email?");

    expect(confirmed).toBe(false);
  });

  it("ConfirmBatchAction_WhenDialogSendsConfirmedTrue_ResolvesTrueAndClosesDialog", async () => {
    const close = vi.fn();
    const handlers: Record<string, (arg: unknown) => void> = {};
    vi.mocked(Office.context.ui.displayDialogAsync).mockImplementation(
      (_url: string, _opts: unknown, cb: (r: { status: string; value: unknown }) => void) => {
        cb({
          status: "succeeded",
          value: {
            close,
            addEventHandler: (eventType: string, handler: (arg: unknown) => void) => {
              handlers[eventType] = handler;
            },
          },
        });
      }
    );

    const promise = confirmBatchAction("Apply triage to 1 email?");
    handlers[Office.EventType.DialogMessageReceived]({
      message: JSON.stringify({ confirmed: true }),
    });

    await expect(promise).resolves.toBe(true);
    expect(close).toHaveBeenCalled();
  });

  it("ConfirmBatchAction_WhenDialogClosedWithoutMessage_ResolvesFalse", async () => {
    const close = vi.fn();
    const handlers: Record<string, (arg: unknown) => void> = {};
    vi.mocked(Office.context.ui.displayDialogAsync).mockImplementation(
      (_url: string, _opts: unknown, cb: (r: { status: string; value: unknown }) => void) => {
        cb({
          status: "succeeded",
          value: {
            close,
            addEventHandler: (eventType: string, handler: (arg: unknown) => void) => {
              handlers[eventType] = handler;
            },
          },
        });
      }
    );

    const promise = confirmBatchAction("Apply triage to 1 email?");
    handlers[Office.EventType.DialogEventReceived]({});

    await expect(promise).resolves.toBe(false);
  });
});
