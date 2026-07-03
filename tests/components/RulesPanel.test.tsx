import React from "react";
import { describe, it, expect, vi, beforeEach } from "vitest";
import { render, screen, fireEvent, waitFor } from "@testing-library/react";
import { RulesPanel } from "../../src/taskpane/components/RulesPanel";
import type { Rule } from "../../src/taskpane/triage-rules";
import type { MailboxAdapter } from "../../src/taskpane/mailbox-adapter";

vi.mock("../../src/taskpane/triage-rules", () => ({
  loadRules: vi.fn(),
  upsertRule: vi.fn(),
  deleteRule: vi.fn(),
  generateRuleId: vi.fn(() => "generated-id"),
}));

vi.mock("../../src/taskpane/triage", () => ({
  runTriage: vi.fn(),
  applyProposals: vi.fn(),
}));

vi.mock("../../src/taskpane/settings", async () => {
  const actual =
    await vi.importActual<typeof import("../../src/taskpane/settings")>("../../src/taskpane/settings");
  return {
    ...actual,
    loadSettings: vi.fn(() => ({
      baseUrl: "https://api.openai.com/v1",
      apiKey: "sk-test",
      model: "gpt-4o-mini",
      graphClientId: "",
    })),
  };
});

import { loadRules, upsertRule, deleteRule } from "../../src/taskpane/triage-rules";
import { runTriage, applyProposals } from "../../src/taskpane/triage";

const RULE_A: Rule = {
  id: "rule-1",
  name: "Vendor invoices",
  when: "Email is a vendor invoice",
  action: { folder: "Finance", categories: ["Invoice"] },
};

function makeAdapter(overrides: Partial<MailboxAdapter> = {}): MailboxAdapter {
  return {
    type: "graph",
    listEmails: vi.fn().mockResolvedValue([]),
    searchEmails: vi.fn().mockResolvedValue([]),
    getEmailBody: vi.fn().mockResolvedValue(""),
    draftNewEmail: vi.fn().mockResolvedValue(undefined),
    replyToEmail: vi.fn().mockResolvedValue(undefined),
    listCalendarEvents: vi.fn().mockResolvedValue([]),
    listFolders: vi.fn().mockResolvedValue([]),
    moveEmail: vi.fn().mockResolvedValue(undefined),
    applyCategories: vi.fn().mockResolvedValue(undefined),
    ...overrides,
  };
}

describe("RulesPanel", () => {
  const onClose = vi.fn();

  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(loadRules).mockReturnValue([]);
  });

  it("RulesPanel_WhenRendered_ShowsExistingRules", () => {
    vi.mocked(loadRules).mockReturnValue([RULE_A]);
    render(<RulesPanel adapter={makeAdapter()} onClose={onClose} />);
    expect(screen.queryByText("Vendor invoices")).not.toBeNull();
    expect(screen.queryByText(/Email is a vendor invoice/)).not.toBeNull();
  });

  it("RulesPanel_WhenNoRules_ShowsEmptyStateMessage", () => {
    render(<RulesPanel adapter={makeAdapter()} onClose={onClose} />);
    expect(screen.queryByText(/no triage rules yet/i)).not.toBeNull();
  });

  it("RulesPanel_WhenCloseClicked_CallsOnClose", () => {
    render(<RulesPanel adapter={makeAdapter()} onClose={onClose} />);
    fireEvent.click(screen.getByRole("button", { name: /close/i }));
    expect(onClose).toHaveBeenCalled();
  });

  it("RulesPanel_WhenAddRuleSubmitted_CallsUpsertRuleWithParsedAction", async () => {
    vi.mocked(upsertRule).mockResolvedValue([RULE_A]);
    render(<RulesPanel adapter={makeAdapter()} onClose={onClose} />);

    fireEvent.change(screen.getByLabelText(/^name$/i), { target: { value: "Vendor invoices" } });
    fireEvent.change(screen.getByLabelText(/when \(natural language/i), {
      target: { value: "Email is a vendor invoice" },
    });
    fireEvent.change(screen.getByLabelText(/move to folder/i), { target: { value: "Finance" } });
    fireEvent.change(screen.getByLabelText(/categories/i), { target: { value: "Invoice, Billing" } });
    fireEvent.click(screen.getByRole("button", { name: /add rule/i }));

    await waitFor(() => expect(upsertRule).toHaveBeenCalled());
    expect(upsertRule).toHaveBeenCalledWith({
      id: "generated-id",
      name: "Vendor invoices",
      when: "Email is a vendor invoice",
      action: { folder: "Finance", categories: ["Invoice", "Billing"] },
    });
  });

  it("RulesPanel_WhenSubmittedWithoutNameOrWhen_ShowsValidationErrorWithoutCallingUpsert", async () => {
    render(<RulesPanel adapter={makeAdapter()} onClose={onClose} />);
    fireEvent.click(screen.getByRole("button", { name: /add rule/i }));
    await waitFor(() => expect(screen.queryByText(/both required/i)).not.toBeNull());
    expect(upsertRule).not.toHaveBeenCalled();
  });

  it("RulesPanel_WhenEditClicked_PopulatesFormAndSavesAsUpdate", async () => {
    vi.mocked(loadRules).mockReturnValue([RULE_A]);
    vi.mocked(upsertRule).mockResolvedValue([RULE_A]);
    render(<RulesPanel adapter={makeAdapter()} onClose={onClose} />);

    fireEvent.click(screen.getByRole("button", { name: /edit vendor invoices/i }));
    expect(screen.getByLabelText(/^name$/i)).toHaveValue("Vendor invoices");

    fireEvent.click(screen.getByRole("button", { name: /save changes/i }));

    await waitFor(() => expect(upsertRule).toHaveBeenCalledWith(expect.objectContaining({ id: "rule-1" })));
  });

  it("RulesPanel_WhenDeleteClicked_CallsDeleteRuleAndUpdatesList", async () => {
    vi.mocked(loadRules).mockReturnValue([RULE_A]);
    vi.mocked(deleteRule).mockResolvedValue([]);
    render(<RulesPanel adapter={makeAdapter()} onClose={onClose} />);

    fireEvent.click(screen.getByRole("button", { name: /delete vendor invoices/i }));

    await waitFor(() => expect(deleteRule).toHaveBeenCalledWith("rule-1"));
    await waitFor(() => expect(screen.queryByText("Vendor invoices")).toBeNull());
  });

  it("RulesPanel_WithImposedOrgPolicy_UsesImposedBaseUrlOverStoredRoamingSetting", async () => {
    vi.mocked(loadRules).mockReturnValue([RULE_A]);
    const adapter = makeAdapter();
    vi.mocked(runTriage).mockResolvedValue({ proposals: [], applied: [], cancelled: false, errors: [] });

    // roamingSettings holds a user-stored endpoint (real settings module —
    // this test file keeps loadSettings/resolveSettings as the actual
    // implementation via importActual).
    vi.mocked(Office.context.roamingSettings.get).mockImplementation((key: string) =>
      key === "baseUrl" ? "https://stored.example/v1" : undefined
    );

    render(
      <RulesPanel
        adapter={adapter}
        onClose={onClose}
        policy={{ baseUrl: "https://imposed.example/v1" }}
      />
    );
    fireEvent.click(screen.getByRole("button", { name: /^sort now$/i }));

    await waitFor(() => expect(runTriage).toHaveBeenCalled());
    const settingsArg = vi.mocked(runTriage).mock.calls[0][2] as { baseUrl: string };
    expect(settingsArg.baseUrl).toBe("https://imposed.example/v1");
  });

  it("RulesPanel_WhenSortNowClicked_RunsTriageInReviewModeAndShowsProposals", async () => {
    vi.mocked(loadRules).mockReturnValue([RULE_A]);
    const adapter = makeAdapter();
    vi.mocked(runTriage).mockResolvedValue({
      proposals: [
        {
          itemId: "msg1",
          subject: "Invoice from Acme",
          ruleId: "rule-1",
          ruleName: "Vendor invoices",
          folder: "Finance",
          categories: ["Invoice"],
        },
      ],
      applied: [],
      cancelled: false,
      errors: [],
    });

    render(<RulesPanel adapter={adapter} onClose={onClose} />);
    fireEvent.click(screen.getByRole("button", { name: /^sort now$/i }));

    await waitFor(() => expect(runTriage).toHaveBeenCalled());
    expect(runTriage).toHaveBeenCalledWith(
      [],
      [RULE_A],
      expect.anything(),
      adapter,
      { autoApply: false }
    );
    expect(await screen.findByText("Invoice from Acme")).not.toBeNull();
    expect(screen.queryByRole("button", { name: /apply 1 proposal/i })).not.toBeNull();
  });

  it("RulesPanel_WhenApplyProposalsClicked_CallsApplyProposalsAndShowsSuccessFeedback", async () => {
    vi.mocked(loadRules).mockReturnValue([RULE_A]);
    const adapter = makeAdapter();
    const proposal = {
      itemId: "msg1",
      subject: "Invoice from Acme",
      ruleId: "rule-1",
      ruleName: "Vendor invoices",
      folder: "Finance",
      categories: ["Invoice"],
    };
    vi.mocked(runTriage).mockResolvedValue({
      proposals: [proposal],
      applied: [],
      cancelled: false,
      errors: [],
    });
    vi.mocked(applyProposals).mockResolvedValue({ applied: [proposal], cancelled: false, errors: [] });

    render(<RulesPanel adapter={adapter} onClose={onClose} />);
    fireEvent.click(screen.getByRole("button", { name: /^sort now$/i }));
    fireEvent.click(await screen.findByRole("button", { name: /apply 1 proposal/i }));

    await waitFor(() => expect(applyProposals).toHaveBeenCalledWith([proposal], adapter));
    expect(await screen.findByText(/applied triage to 1 email/i)).not.toBeNull();
  });

  it("RulesPanel_WithoutAdapter_DisablesSortNowButton", () => {
    vi.mocked(loadRules).mockReturnValue([RULE_A]);
    render(<RulesPanel adapter={null} onClose={onClose} />);
    expect(screen.getByRole("button", { name: /^sort now$/i })).toBeDisabled();
  });
});
