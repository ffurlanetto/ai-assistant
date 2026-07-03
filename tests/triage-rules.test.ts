import { describe, it, expect, vi, beforeEach } from "vitest";
import {
  loadRules,
  saveRules,
  upsertRule,
  deleteRule,
  generateRuleId,
  MAX_RULES_BYTES,
  type Rule,
} from "../src/taskpane/triage-rules";

const RULE_A: Rule = {
  id: "rule-1",
  name: "Vendor invoices",
  when: "Email is a vendor invoice or billing statement",
  action: { folder: "Finance", categories: ["Invoice"] },
};

const RULE_B: Rule = {
  id: "rule-2",
  name: "Newsletters",
  when: "Email is a marketing newsletter",
  action: { categories: ["Newsletter"] },
};

describe("loadRules", () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it("LoadRules_WithNoStoredValue_ReturnsEmptyArray", () => {
    vi.mocked(Office.context.roamingSettings.get).mockReturnValue(undefined);
    expect(loadRules()).toEqual([]);
  });

  it("LoadRules_WithStoredJson_ReturnsParsedRules", () => {
    vi.mocked(Office.context.roamingSettings.get).mockImplementation((key: string) =>
      key === "triageRules" ? JSON.stringify([RULE_A, RULE_B]) : undefined
    );
    expect(loadRules()).toEqual([RULE_A, RULE_B]);
  });

  it("LoadRules_WithCorruptJson_ReturnsEmptyArrayWithoutThrowing", () => {
    vi.mocked(Office.context.roamingSettings.get).mockImplementation((key: string) =>
      key === "triageRules" ? "{not valid json" : undefined
    );
    expect(loadRules()).toEqual([]);
  });

  it("LoadRules_WithNonArrayJson_ReturnsEmptyArray", () => {
    vi.mocked(Office.context.roamingSettings.get).mockImplementation((key: string) =>
      key === "triageRules" ? JSON.stringify({ not: "an array" }) : undefined
    );
    expect(loadRules()).toEqual([]);
  });

  it("LoadRules_WithMalformedEntry_FiltersItOutButKeepsValidOnes", () => {
    vi.mocked(Office.context.roamingSettings.get).mockImplementation((key: string) =>
      key === "triageRules"
        ? JSON.stringify([RULE_A, { id: "bad", name: "missing when/action" }])
        : undefined
    );
    expect(loadRules()).toEqual([RULE_A]);
  });
});

describe("saveRules", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(Office.context.roamingSettings.saveAsync).mockImplementation(
      (cb?: (result: { status: string }) => void) => {
        cb?.({ status: "succeeded" });
      }
    );
  });

  it("SaveRules_WithValidList_StoresJsonAndSaves", async () => {
    await saveRules([RULE_A]);
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith(
      "triageRules",
      JSON.stringify([RULE_A])
    );
    expect(Office.context.roamingSettings.saveAsync).toHaveBeenCalled();
  });

  it("SaveRules_WhenSaveAsyncFails_ThrowsError", async () => {
    vi.mocked(Office.context.roamingSettings.saveAsync).mockImplementation(
      (cb?: (result: { status: string; error?: { message: string } }) => void) => {
        cb?.({ status: "failed", error: { message: "Network error" } });
      }
    );
    await expect(saveRules([RULE_A])).rejects.toThrow("Failed to save triage rules: Network error");
  });

  it("SaveRules_WithOversizedList_ThrowsWithoutSaving", async () => {
    const huge: Rule[] = Array.from({ length: 2000 }, (_, i) => ({
      id: `rule-${i}`,
      name: `Rule number ${i} with a fairly long descriptive name`,
      when: `Condition text for rule ${i} describing a fairly specific scenario in detail`,
      action: { folder: `Folder${i}`, categories: [`Category${i}`, `Other${i}`] },
    }));
    await expect(saveRules(huge)).rejects.toThrow(/exceed/i);
    expect(Office.context.roamingSettings.set).not.toHaveBeenCalledWith(
      "triageRules",
      expect.anything()
    );
  });

  it("MaxRulesBytes_IsUnderRoamingSettingsCeiling", () => {
    expect(MAX_RULES_BYTES).toBeLessThan(32 * 1024);
  });

  it("MaxRulesBytes_LeavesRealHeadroomForOtherRoamingSettingsKeys", () => {
    // Rules share the 32 KB roamingSettings ceiling with base settings
    // (baseUrl/apiKey/model/graphClientId) and the style profile. Budgets
    // must compose: MAX_RULES_BYTES alone should leave several KB of
    // headroom rather than "generously" eating the whole ceiling.
    expect(MAX_RULES_BYTES).toBeLessThanOrEqual(20 * 1024);
  });

  it("SaveRules_WithMultiByteContentOverByteLimitButUnderCodeUnitLimit_Throws", async () => {
    // A single BMP CJK character is 1 UTF-16 code unit (`.length` counts 1)
    // but 3 UTF-8 bytes. Build a rule list whose `.length` is comfortably
    // under MAX_RULES_BYTES while its real UTF-8 byte size exceeds it —
    // proving the guard measures bytes, not UTF-16 code units.
    const rules: Rule[] = [
      {
        id: "rule-multibyte",
        name: "漢".repeat(Math.ceil(MAX_RULES_BYTES / 3) + 500),
        when: "condition",
        action: { folder: "Folder" },
      },
    ];
    const json = JSON.stringify(rules);
    expect(json.length).toBeLessThan(MAX_RULES_BYTES);
    expect(new TextEncoder().encode(json).length).toBeGreaterThan(MAX_RULES_BYTES);

    await expect(saveRules(rules)).rejects.toThrow(/exceed/i);
    expect(Office.context.roamingSettings.set).not.toHaveBeenCalledWith(
      "triageRules",
      expect.anything()
    );
  });
});

describe("generateRuleId", () => {
  it("GenerateRuleId_CalledTwice_ReturnsDifferentIds", () => {
    expect(generateRuleId()).not.toBe(generateRuleId());
  });
});

describe("upsertRule", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(Office.context.roamingSettings.saveAsync).mockImplementation(
      (cb?: (result: { status: string }) => void) => {
        cb?.({ status: "succeeded" });
      }
    );
  });

  it("UpsertRule_WithNewId_AppendsToEmptyList", async () => {
    vi.mocked(Office.context.roamingSettings.get).mockReturnValue(undefined);
    const result = await upsertRule(RULE_A);
    expect(result).toEqual([RULE_A]);
    expect(Office.context.roamingSettings.set).toHaveBeenCalledWith(
      "triageRules",
      JSON.stringify([RULE_A])
    );
  });

  it("UpsertRule_WithExistingId_ReplacesInPlace", async () => {
    vi.mocked(Office.context.roamingSettings.get).mockImplementation((key: string) =>
      key === "triageRules" ? JSON.stringify([RULE_A, RULE_B]) : undefined
    );
    const updated: Rule = { ...RULE_A, name: "Vendor invoices (updated)" };
    const result = await upsertRule(updated);
    expect(result).toEqual([updated, RULE_B]);
  });
});

describe("deleteRule", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    vi.mocked(Office.context.roamingSettings.saveAsync).mockImplementation(
      (cb?: (result: { status: string }) => void) => {
        cb?.({ status: "succeeded" });
      }
    );
  });

  it("DeleteRule_WithExistingId_RemovesItAndPersists", async () => {
    vi.mocked(Office.context.roamingSettings.get).mockImplementation((key: string) =>
      key === "triageRules" ? JSON.stringify([RULE_A, RULE_B]) : undefined
    );
    const result = await deleteRule("rule-1");
    expect(result).toEqual([RULE_B]);
  });

  it("DeleteRule_WithUnknownId_IsANoOpAndPersistsUnchangedList", async () => {
    vi.mocked(Office.context.roamingSettings.get).mockImplementation((key: string) =>
      key === "triageRules" ? JSON.stringify([RULE_A]) : undefined
    );
    const result = await deleteRule("does-not-exist");
    expect(result).toEqual([RULE_A]);
  });
});
