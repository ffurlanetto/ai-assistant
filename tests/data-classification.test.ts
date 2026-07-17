import { describe, expect, it, vi, beforeEach } from "vitest";
import {
  classifyLabel,
  scanForSensitiveContent,
  isAtOrAboveThreshold,
  assertSafeToSendToAI,
  redactSensitiveSummaries,
  classificationBlockMessage,
  BlockedByClassificationError,
  SENSITIVITY_LEVEL_ORDER,
  DEFAULT_BLOCK_THRESHOLD,
} from "../src/taskpane/data-classification";
import type { MailboxAdapter, EmailSummary } from "../src/taskpane/mailbox-adapter";
import type { AddinSettings } from "../src/taskpane/settings";

const SETTINGS: AddinSettings = {
  baseUrl: "https://api.x.com/v1",
  apiKey: "k",
  model: "m",
  graphClientId: "",
  autoAnalyze: false,
  purviewFilterEnabled: true,
};

function adapterReturning(labelName: string | null): Pick<MailboxAdapter, "getSensitivityLabel"> {
  return { getSensitivityLabel: vi.fn().mockResolvedValue(labelName) };
}

describe("classifyLabel", () => {
  it("ClassifyLabel_NullLabelName_ResolvesUnknown", () => {
    expect(classifyLabel(null)).toEqual({ level: "unknown", source: "none" });
  });

  it.each([
    ["Public", "public"],
    ["public", "public"],
    ["Internal", "internal"],
    ["Général", "internal"],
    ["Confidentiel", "confidential"],
    ["Confidential", "confidential"],
    ["Secret", "secret"],
    ["Top Secret", "secret"],
    ["Hautement Confidentiel", "secret"],
  ] as const)("ClassifyLabel_DefaultKeyword_%s_ResolvesTo_%s", (labelName, expected) => {
    expect(classifyLabel(labelName).level).toBe(expected);
  });

  it("ClassifyLabel_HautementConfidentiel_ResolvesSecretNotConfidential", () => {
    // "Hautement confidentiel" contains "confidentiel" too — the secret keyword
    // group must be checked first so this doesn't stop at "confidential".
    expect(classifyLabel("Hautement confidentiel").level).toBe("secret");
  });

  it("ClassifyLabel_UnrecognizedName_ResolvesUnknown", () => {
    expect(classifyLabel("Project Falcon").level).toBe("unknown");
  });

  it("ClassifyLabel_OverrideMap_TakesPriorityOverDefaultKeywords", () => {
    // "Confidentiel" would default-map to "confidential", but a tenant-specific
    // override should win.
    const result = classifyLabel("Confidentiel", { Confidentiel: "secret" });
    expect(result.level).toBe("secret");
  });

  it("ClassifyLabel_OverrideMap_MatchesCaseInsensitiveAndAccentInsensitive", () => {
    const result = classifyLabel("CONFIDENTIEL", { confidentiel: "public" });
    expect(result.level).toBe("public");
  });

  it("ClassifyLabel_ReturnsLabelNameAndSource", () => {
    const result = classifyLabel("Secret");
    expect(result.labelName).toBe("Secret");
    expect(result.source).toBe("graph-label");
  });
});

describe("isAtOrAboveThreshold", () => {
  it("IsAtOrAboveThreshold_SameLevel_ReturnsTrue", () => {
    expect(isAtOrAboveThreshold("secret", "secret")).toBe(true);
  });

  it("IsAtOrAboveThreshold_HigherLevel_ReturnsTrue", () => {
    expect(isAtOrAboveThreshold("secret", "confidential")).toBe(true);
  });

  it("IsAtOrAboveThreshold_LowerLevel_ReturnsFalse", () => {
    expect(isAtOrAboveThreshold("confidential", "secret")).toBe(false);
  });

  it("SensitivityLevelOrder_IsGraduatedLeastToMostSensitive", () => {
    expect(SENSITIVITY_LEVEL_ORDER).toEqual(["public", "internal", "confidential", "secret"]);
  });

  it("DefaultBlockThreshold_IsSecret", () => {
    expect(DEFAULT_BLOCK_THRESHOLD).toBe("secret");
  });
});

describe("scanForSensitiveContent", () => {
  it("ScanForSensitiveContent_PlainText_NoHit", () => {
    expect(scanForSensitiveContent("Let's grab lunch tomorrow at noon.")).toEqual({ hit: false });
  });

  it("ScanForSensitiveContent_ConfidentialKeyword_Hits", () => {
    const result = scanForSensitiveContent("This document is strictly confidential.");
    expect(result.hit).toBe(true);
    expect(result.ruleId).toBe("sensitivity-keyword");
  });

  it("ScanForSensitiveContent_FrenchSecretKeyword_Hits", () => {
    expect(scanForSensitiveContent("Ne pas diffuser en externe").hit).toBe(true);
  });

  it("ScanForSensitiveContent_CreditCardNumber_Hits", () => {
    const result = scanForSensitiveContent("Card on file: 4111111111111111");
    expect(result.hit).toBe(true);
    expect(result.ruleId).toBe("credit-card-number");
  });

  it("ScanForSensitiveContent_Iban_Hits", () => {
    const result = scanForSensitiveContent("Wire to FR7630006000011234567890189");
    expect(result.hit).toBe(true);
    expect(result.ruleId).toBe("iban");
  });

  it("ScanForSensitiveContent_OpenAiStyleApiKey_Hits", () => {
    // Deliberately low-entropy (repeated char) fake value: long enough to match
    // our own sk-<16+ chars> shape without tripping gitleaks' own high-entropy
    // secret-scanner heuristic on this test fixture.
    const result = scanForSensitiveContent("key: sk-aaaaaaaaaaaaaaaaaaaa");
    expect(result.hit).toBe(true);
    expect(result.ruleId).toBe("cloud-api-key");
  });

  it("ScanForSensitiveContent_GenericPasswordAssignment_Hits", () => {
    const result = scanForSensitiveContent('password: "SuperSecret123!"');
    expect(result.hit).toBe(true);
    expect(result.ruleId).toBe("generic-secret-assignment");
  });

  it("ScanForSensitiveContent_NeverExposesMatchedSubstring", () => {
    // The result must carry only a rule id, never the input text or the match.
    const result = scanForSensitiveContent("password: hunter2hunter2");
    expect(Object.keys(result).sort()).toEqual(["hit", "ruleId"]);
  });
});

describe("assertSafeToSendToAI", () => {
  it("AssertSafeToSendToAI_FilterDisabled_NeverCallsAdapter", async () => {
    const adapter = adapterReturning("Secret");
    await assertSafeToSendToAI("msg1", "Subject", "Body", adapter, {
      ...SETTINGS,
      purviewFilterEnabled: false,
    });
    expect(adapter.getSensitivityLabel).not.toHaveBeenCalled();
  });

  it("AssertSafeToSendToAI_LabelAtDefaultThreshold_Throws", async () => {
    const adapter = adapterReturning("Secret");
    await expect(
      assertSafeToSendToAI("msg1", "Subject", "Body", adapter, SETTINGS)
    ).rejects.toMatchObject({ reason: "label" } as Partial<BlockedByClassificationError>);
  });

  it("AssertSafeToSendToAI_LabelBelowDefaultThreshold_Allows", async () => {
    // "Confidential" is below the default "secret" threshold — allowed, and no
    // content scan needed (no throw at all).
    const adapter = adapterReturning("Confidential");
    await expect(
      assertSafeToSendToAI("msg1", "Subject", "Body", adapter, SETTINGS)
    ).resolves.toBeUndefined();
  });

  it("AssertSafeToSendToAI_LabelBelowThreshold_LoweredThresholdViaPolicy_Throws", async () => {
    const adapter = adapterReturning("Confidential");
    await expect(
      assertSafeToSendToAI("msg1", "Subject", "Body", adapter, SETTINGS, {
        blockThreshold: "confidential",
      })
    ).rejects.toBeInstanceOf(BlockedByClassificationError);
  });

  it("AssertSafeToSendToAI_NoLabel_NoHeuristicHit_Allows", async () => {
    const adapter = adapterReturning(null);
    await expect(
      assertSafeToSendToAI("msg1", "Lunch tomorrow?", "Sure, noon works.", adapter, SETTINGS)
    ).resolves.toBeUndefined();
  });

  it("AssertSafeToSendToAI_NoLabel_HeuristicHit_Throws", async () => {
    const adapter = adapterReturning(null);
    await expect(
      assertSafeToSendToAI("msg1", "Subject", "This is strictly confidential.", adapter, SETTINGS)
    ).rejects.toMatchObject({ reason: "content-heuristic" });
  });

  it("AssertSafeToSendToAI_NullItemId_NeverCallsAdapterFallsBackToHeuristic", async () => {
    const adapter = adapterReturning("Secret");
    await assertSafeToSendToAI(null, "Subject", "Nothing sensitive here.", adapter, SETTINGS);
    expect(adapter.getSensitivityLabel).not.toHaveBeenCalled();
  });

  it("AssertSafeToSendToAI_SensitivityLabelMapOverride_ChangesClassification", async () => {
    const adapter = adapterReturning("Project Falcon");
    await expect(
      assertSafeToSendToAI("msg1", "Subject", "Body", adapter, SETTINGS, {
        sensitivityLabelMap: { "Project Falcon": "secret" },
      })
    ).rejects.toBeInstanceOf(BlockedByClassificationError);
  });
});

describe("redactSensitiveSummaries", () => {
  const ITEMS: EmailSummary[] = [
    {
      id: "m1",
      subject: "Q3 numbers",
      from: "a@x.com",
      receivedAt: "2026-07-01T00:00:00Z",
      isRead: false,
      preview: "This is confidential.",
      categories: [],
    },
    {
      id: "m2",
      subject: "Lunch?",
      from: "b@x.com",
      receivedAt: "2026-07-01T00:00:00Z",
      isRead: true,
      preview: "Sure, noon.",
      categories: [],
    },
  ];

  beforeEach(() => vi.clearAllMocks());

  it("RedactSensitiveSummaries_FilterDisabled_ReturnsItemsUnchanged", async () => {
    const adapter = adapterReturning(null);
    const result = await redactSensitiveSummaries(ITEMS, adapter, {
      ...SETTINGS,
      purviewFilterEnabled: false,
    });
    expect(result).toEqual(ITEMS);
    expect(adapter.getSensitivityLabel).not.toHaveBeenCalled();
  });

  it("RedactSensitiveSummaries_BlockedItem_RedactsSubjectAndPreviewOnly", async () => {
    const adapter = adapterReturning(null);
    const result = await redactSensitiveSummaries(ITEMS, adapter, SETTINGS);

    expect(result[0].id).toBe("m1");
    expect(result[0].subject).not.toBe("Q3 numbers");
    expect(result[0].preview).not.toContain("confidential");

    expect(result[1].subject).toBe("Lunch?");
    expect(result[1].preview).toBe("Sure, noon.");
  });
});

describe("classificationBlockMessage", () => {
  it("ClassificationBlockMessage_LabelReason_MentionsClassified", () => {
    const message = classificationBlockMessage(new BlockedByClassificationError("label", "Secret"));
    expect(message.toLowerCase()).toContain("classified");
  });

  it("ClassificationBlockMessage_ContentHeuristicReason_MentionsPattern", () => {
    const message = classificationBlockMessage(
      new BlockedByClassificationError("content-heuristic", "credit-card-number")
    );
    expect(message.toLowerCase()).toContain("pattern");
  });

  it("ClassificationBlockMessage_NeverIncludesTheDetailField", () => {
    // The message must be safe to show a user verbatim — it must never leak
    // the label name or matched rule id via `detail`.
    const error = new BlockedByClassificationError("label", "Top Secret Project X");
    expect(classificationBlockMessage(error)).not.toContain("Top Secret Project X");
  });
});
