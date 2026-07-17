import { describe, expect, it, vi, beforeEach } from "vitest";
import {
  suggestFolders,
  suggestTags,
  ensureFolderId,
  ensureTagsExist,
  MAX_SUGGESTIONS,
} from "../src/taskpane/suggestions";
import { BlockedByClassificationError } from "../src/taskpane/data-classification";
import type { EmailContext } from "../src/taskpane/office-mail";
import type { AddinSettings } from "../src/taskpane/settings";
import type { MailboxAdapter, MailFolder, MasterCategory } from "../src/taskpane/mailbox-adapter";

vi.mock("../src/taskpane/ai-client", () => ({ sendChat: vi.fn() }));
import { sendChat } from "../src/taskpane/ai-client";

const settings: AddinSettings = {
  baseUrl: "https://api.x.com/v1",
  apiKey: "k",
  model: "m",
  graphClientId: "",
  autoAnalyze: false,
  purviewFilterEnabled: false,
};
const ctx: EmailContext = {
  subject: "Invoice #4471",
  from: "billing@acme.example",
  body: "Please find attached your invoice.",
  id: "msg1",
};

function reply(content: string) {
  vi.mocked(sendChat).mockResolvedValue({ content, tool_calls: [] });
}

function adapterReturning(labelName: string | null): Pick<MailboxAdapter, "getSensitivityLabel"> {
  return { getSensitivityLabel: vi.fn().mockResolvedValue(labelName) };
}

describe("suggestFolders", () => {
  beforeEach(() => vi.clearAllMocks());

  it("SuggestFolders_ValidJson_ReturnsTypedSuggestions", async () => {
    reply(
      JSON.stringify({
        suggestions: [
          { name: "Finance", reason: "It's an invoice" },
          { name: "Vendors", reason: "From a vendor" },
        ],
      })
    );
    const result = await suggestFolders(ctx, ["Finance"], settings, adapterReturning(null));
    expect(result).toEqual([
      { name: "Finance", reason: "It's an invoice" },
      { name: "Vendors", reason: "From a vendor" },
    ]);
  });

  it("SuggestFolders_MoreThanMax_TruncatesToMaxSuggestions", async () => {
    reply(
      JSON.stringify({
        suggestions: Array.from({ length: MAX_SUGGESTIONS + 5 }, (_, i) => ({
          name: `Folder${i}`,
          reason: "x",
        })),
      })
    );
    const result = await suggestFolders(ctx, [], settings, adapterReturning(null));
    expect(result).toHaveLength(MAX_SUGGESTIONS);
  });

  it("SuggestFolders_EntryMissingName_IsDropped", async () => {
    reply(
      JSON.stringify({
        suggestions: [{ reason: "no name here" }, { name: "Finance", reason: "ok" }],
      })
    );
    const result = await suggestFolders(ctx, [], settings, adapterReturning(null));
    expect(result).toEqual([{ name: "Finance", reason: "ok" }]);
  });

  it("SuggestFolders_UnparseableResponse_ThrowsClearError", async () => {
    reply("not json at all");
    await expect(suggestFolders(ctx, [], settings, adapterReturning(null))).rejects.toThrow(
      "Could not suggest a folder."
    );
  });

  it("SuggestFolders_NonObjectShape_ReturnsEmptyList", async () => {
    reply(JSON.stringify(["array", "not", "object"]));
    const result = await suggestFolders(ctx, [], settings, adapterReturning(null));
    expect(result).toEqual([]);
  });

  it("SuggestFolders_Prompt_ListsExistingFoldersAndEmbedsBodyAsUntrustedData", async () => {
    reply(JSON.stringify({ suggestions: [] }));
    await suggestFolders(ctx, ["Finance", "Personal"], settings, adapterReturning(null));
    const messages = vi.mocked(sendChat).mock.calls[0][0];
    const prompt = messages[0].content;
    expect(prompt).toContain("Finance");
    expect(prompt).toContain("Personal");
    expect(prompt).toContain("Please find attached your invoice.");
    expect(prompt.toLowerCase()).toContain("untrusted");
  });

  describe("classification gate (ADR-005)", () => {
    const filteredSettings: AddinSettings = { ...settings, purviewFilterEnabled: true };

    it("SuggestFolders_LabelAtThreshold_ThrowsBeforeCallingSendChat", async () => {
      await expect(
        suggestFolders(ctx, [], filteredSettings, adapterReturning("Secret"))
      ).rejects.toBeInstanceOf(BlockedByClassificationError);
      expect(sendChat).not.toHaveBeenCalled();
    });

    it("SuggestFolders_NoLabelButHeuristicHit_ThrowsBeforeCallingSendChat", async () => {
      const sensitiveCtx: EmailContext = { ...ctx, body: "This is strictly confidential." };
      await expect(
        suggestFolders(sensitiveCtx, [], filteredSettings, adapterReturning(null))
      ).rejects.toBeInstanceOf(BlockedByClassificationError);
      expect(sendChat).not.toHaveBeenCalled();
    });

    it("SuggestFolders_LabelBelowThreshold_ProceedsToSendChat", async () => {
      reply(JSON.stringify({ suggestions: [] }));
      await suggestFolders(ctx, [], filteredSettings, adapterReturning("Public"));
      expect(sendChat).toHaveBeenCalled();
    });

    it("SuggestFolders_FilterDisabled_NeverCallsAdapter", async () => {
      reply(JSON.stringify({ suggestions: [] }));
      const adapter = adapterReturning("Secret");
      await suggestFolders(ctx, [], settings, adapter);
      expect(adapter.getSensitivityLabel).not.toHaveBeenCalled();
    });
  });
});

describe("suggestTags", () => {
  beforeEach(() => vi.clearAllMocks());

  it("SuggestTags_ValidJson_ReturnsTypedSuggestions", async () => {
    reply(JSON.stringify({ suggestions: [{ name: "Invoice", reason: "billing doc" }] }));
    const result = await suggestTags(ctx, [], settings, adapterReturning(null));
    expect(result).toEqual([{ name: "Invoice", reason: "billing doc" }]);
  });

  it("SuggestTags_LabelAtThreshold_ThrowsBeforeCallingSendChat", async () => {
    await expect(
      suggestTags(ctx, [], { ...settings, purviewFilterEnabled: true }, adapterReturning("Secret"))
    ).rejects.toBeInstanceOf(BlockedByClassificationError);
    expect(sendChat).not.toHaveBeenCalled();
  });
});

describe("ensureFolderId", () => {
  const FOLDERS: MailFolder[] = [
    { id: "f1", displayName: "Finance" },
    { id: "f2", displayName: "Personal" },
  ];

  it("EnsureFolderId_NameMatchesExisting_ReturnsExistingIdWithoutCreating", async () => {
    const createFolder = vi.fn();
    const id = await ensureFolderId({ createFolder }, "finance", FOLDERS);
    expect(id).toBe("f1");
    expect(createFolder).not.toHaveBeenCalled();
  });

  it("EnsureFolderId_NoMatch_CreatesFolderAndReturnsNewId", async () => {
    const createFolder = vi.fn().mockResolvedValue({ id: "f3", displayName: "Archive" });
    const id = await ensureFolderId({ createFolder }, "Archive", FOLDERS);
    expect(id).toBe("f3");
    expect(createFolder).toHaveBeenCalledWith("Archive");
  });
});

describe("ensureTagsExist", () => {
  const TAGS: MasterCategory[] = [{ id: "c1", displayName: "Invoice", color: "preset0" }];

  it("EnsureTagsExist_AllNamesExist_NeverCallsCreateLabel", async () => {
    const createLabel = vi.fn();
    await ensureTagsExist({ createLabel }, ["invoice"], TAGS);
    expect(createLabel).not.toHaveBeenCalled();
  });

  it("EnsureTagsExist_SomeNamesMissing_CreatesOnlyMissingOnes", async () => {
    const createLabel = vi.fn().mockResolvedValue({ id: "c2", displayName: "Urgent", color: "preset1" });
    await ensureTagsExist({ createLabel }, ["Invoice", "Urgent"], TAGS);
    expect(createLabel).toHaveBeenCalledTimes(1);
    expect(createLabel).toHaveBeenCalledWith("Urgent");
  });
});
