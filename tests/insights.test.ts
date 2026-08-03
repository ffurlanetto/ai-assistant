import { describe, expect, it, vi, beforeEach } from "vitest";
import {
  classifyEmail,
  INVALID_JSON_MESSAGE,
  MAX_ASKS,
  MAX_INTENT_CHARS,
} from "../src/taskpane/insights";
import { BlockedByClassificationError } from "../src/taskpane/data-classification";
import type { EmailContext } from "../src/taskpane/office-mail";
import type { AddinSettings } from "../src/taskpane/settings";
import type { MailboxAdapter } from "../src/taskpane/mailbox-adapter";

// Only `sendChat` is stubbed. `AiError` must stay the real class — insights.ts
// throws it, and the assertions below check `instanceof` against it.
vi.mock("../src/taskpane/ai-client", async (importOriginal) => ({
  ...(await importOriginal<typeof import("../src/taskpane/ai-client")>()),
  sendChat: vi.fn(),
}));
import { AiError, sendChat } from "../src/taskpane/ai-client";

const settings: AddinSettings = {
  baseUrl: "https://api.x.com/v1",
  apiKey: "k",
  model: "m",
  graphClientId: "",
  autoAnalyze: false,
  purviewFilterEnabled: false,
};
const ctx: EmailContext = { subject: "Invoice due", from: "billing@x.com", body: "Please pay by Friday." };

function reply(content: string) {
  vi.mocked(sendChat).mockResolvedValue({ content, tool_calls: [] });
}

function adapterReturning(labelName: string | null): Pick<MailboxAdapter, "getSensitivityLabel"> {
  return { getSensitivityLabel: vi.fn().mockResolvedValue(labelName) };
}

describe("classifyEmail", () => {
  beforeEach(() => vi.clearAllMocks());

  it("classifyEmail_ValidJson_ReturnsTypedInsight", async () => {
    reply(JSON.stringify({ urgency: "high", actions: ["reply"], asks: ["pay by Friday"], intent: "Wants payment" }));
    const r = await classifyEmail(ctx, settings);
    expect(r).toEqual({
      urgency: "high",
      actions: ["reply"],
      asks: ["pay by Friday"],
      intent: "Wants payment",
      phishingSuspected: false,
      phishingSignals: [],
    });
  });

  it("classifyEmail_UnknownUrgency_CoercesToNormal", async () => {
    reply(JSON.stringify({ urgency: "critical", actions: [], asks: [], intent: "x" }));
    expect((await classifyEmail(ctx, settings)).urgency).toBe("normal");
  });

  it("classifyEmail_OutOfVocabActions_AreDropped", async () => {
    reply(JSON.stringify({ urgency: "low", actions: ["reply", "nuke", "delegate"], asks: [], intent: "x" }));
    expect((await classifyEmail(ctx, settings)).actions).toEqual(["reply", "delegate"]);
  });

  it("classifyEmail_AsksExceedCap_TruncatedToMax", async () => {
    reply(JSON.stringify({ urgency: "low", actions: [], asks: Array.from({ length: MAX_ASKS + 3 }, (_, i) => `a${i}`), intent: "x" }));
    expect((await classifyEmail(ctx, settings)).asks).toHaveLength(MAX_ASKS);
  });

  it("classifyEmail_IntentTooLong_Truncated", async () => {
    reply(JSON.stringify({ urgency: "low", actions: [], asks: [], intent: "z".repeat(MAX_INTENT_CHARS + 50) }));
    expect((await classifyEmail(ctx, settings)).intent).toHaveLength(MAX_INTENT_CHARS);
  });

  it("classifyEmail_CodeFencedJson_IsParsed", async () => {
    reply('```json\n{"urgency":"normal","actions":[],"asks":[],"intent":"ok"}\n```');
    expect((await classifyEmail(ctx, settings)).intent).toBe("ok");
  });

  it("classifyEmail_UnparseableResponse_ThrowsClearError", async () => {
    reply("not json at all");
    await expect(classifyEmail(ctx, settings)).rejects.toThrow(INVALID_JSON_MESSAGE);
  });

  it("classifyEmail_NonObjectShape_ThrowsClearError", async () => {
    reply(JSON.stringify(["array", "not", "object"]));
    await expect(classifyEmail(ctx, settings)).rejects.toThrow(INVALID_JSON_MESSAGE);
  });

  // The code is what the banner shows and what docs/error-codes.md documents,
  // so it's part of the contract, not an implementation detail.
  it("classifyEmail_UnparseableResponse_ThrowsAiErrorWithInvalidJsonCode", async () => {
    reply("not json at all");
    await expect(classifyEmail(ctx, settings)).rejects.toMatchObject({
      name: "AiError",
      errorCode: "INSIGHT_INVALID_JSON",
    });
  });

  // The model's raw reply is derived from email content; it must not ride out
  // on an error that the UI displays (A3/B3, ADR-005).
  it("classifyEmail_UnparseableResponse_DoesNotLeakTheModelReply", async () => {
    reply("SECRET-MERGER-PROJECT-ATLAS");
    await expect(classifyEmail(ctx, settings)).rejects.toSatisfy(
      (e: unknown) => e instanceof AiError && !e.message.includes("SECRET-MERGER-PROJECT-ATLAS")
    );
  });

  it("classifyEmail_MissingOrNonArrayFields_CoerceToDefaults", async () => {
    reply(JSON.stringify({ urgency: "low", actions: "reply", asks: 42, intent: 7 }));
    const r = await classifyEmail(ctx, settings);
    expect(r).toEqual({
      urgency: "low",
      actions: [],
      asks: [],
      intent: "",
      phishingSuspected: false,
      phishingSignals: [],
    });
  });

  it("classifyEmail_AsksWithNonStringEntries_AreFiltered", async () => {
    reply(JSON.stringify({ urgency: "low", actions: [], asks: ["keep", 3, null, "me"], intent: "x" }));
    expect((await classifyEmail(ctx, settings)).asks).toEqual(["keep", "me"]);
  });

  it("classifyEmail_Prompt_EmbedsBodyAsUntrustedData", async () => {
    reply(JSON.stringify({ urgency: "low", actions: [], asks: [], intent: "x" }));
    await classifyEmail(ctx, settings);
    const messages = vi.mocked(sendChat).mock.calls[0][0];
    const prompt = messages[0].content;
    expect(prompt).toContain("Please pay by Friday.");
    expect(prompt.toLowerCase()).toContain("untrusted");
  });

  describe("classification gate (ADR-005)", () => {
    const filteredSettings: AddinSettings = { ...settings, purviewFilterEnabled: true };
    // A resolvable id is required to exercise the label-lookup path — without
    // one, the gate always falls back to the content heuristic (see the null
    // itemId behavior covered in data-classification.test.ts).
    const ctxWithId: EmailContext = { ...ctx, id: "msg1" };

    it("classifyEmail_LabelAtThreshold_ThrowsBeforeCallingSendChat", async () => {
      const adapter = adapterReturning("Secret");
      await expect(classifyEmail(ctxWithId, filteredSettings, adapter)).rejects.toBeInstanceOf(
        BlockedByClassificationError
      );
      expect(sendChat).not.toHaveBeenCalled();
    });

    it("classifyEmail_NoLabelButHeuristicHit_ThrowsBeforeCallingSendChat", async () => {
      const adapter = adapterReturning(null);
      const sensitiveCtx: EmailContext = { ...ctx, body: "This contract is strictly confidential." };
      await expect(classifyEmail(sensitiveCtx, filteredSettings, adapter)).rejects.toBeInstanceOf(
        BlockedByClassificationError
      );
      expect(sendChat).not.toHaveBeenCalled();
    });

    it("classifyEmail_LabelBelowThreshold_ProceedsToSendChat", async () => {
      reply(JSON.stringify({ urgency: "low", actions: [], asks: [], intent: "x" }));
      const adapter = adapterReturning("Public");
      await expect(classifyEmail(ctxWithId, filteredSettings, adapter)).resolves.toBeDefined();
      expect(sendChat).toHaveBeenCalled();
    });

    it("classifyEmail_FilterDisabled_NeverCallsAdapter", async () => {
      reply(JSON.stringify({ urgency: "low", actions: [], asks: [], intent: "x" }));
      const adapter = adapterReturning("Secret");
      await classifyEmail(ctxWithId, settings, adapter);
      expect(adapter.getSensitivityLabel).not.toHaveBeenCalled();
    });
  });

  describe("phishing signal (Axis 6)", () => {
    it("classifyEmail_WithNoPhishingSignals_ReturnsNotSuspected", async () => {
      reply(JSON.stringify({ urgency: "low", actions: [], asks: [], intent: "x" }));
      const r = await classifyEmail(ctx, settings);
      expect(r.phishingSuspected).toBe(false);
      expect(r.phishingSignals).toEqual([]);
    });

    it("classifyEmail_WithOnlyOneSignal_ReturnsNotSuspected", async () => {
      reply(JSON.stringify({ urgency: "low", actions: [], asks: [], intent: "x" }));
      const oneSignalCtx: EmailContext = {
        ...ctx,
        subject: "Urgent action required",
      };
      const r = await classifyEmail(oneSignalCtx, settings);
      expect(r.phishingSuspected).toBe(false);
      expect(r.phishingSignals).toEqual(["urgency-language"]);
    });

    it("classifyEmail_WithTwoOrMoreSignals_ReturnsSuspectedAndListsSignals", async () => {
      reply(JSON.stringify({ urgency: "high", actions: [], asks: [], intent: "x" }));
      const phishingCtx: EmailContext = {
        subject: "Your account will be suspended",
        from: "billing@paypal-verify.ru",
        fromDisplayName: "billing@paypal.com",
        body: "Verify your account immediately or it will be locked.",
      };
      const r = await classifyEmail(phishingCtx, settings);
      expect(r.phishingSuspected).toBe(true);
      expect(r.phishingSignals).toEqual(
        expect.arrayContaining(["sender-domain-mismatch", "urgency-language"])
      );
    });

    it("classifyEmail_PhishingDetection_NeverCallsSendChatForSignals", async () => {
      // The phishing heuristic is deterministic/local — it must not add a
      // second AI call on top of the one used for urgency/action classification.
      reply(JSON.stringify({ urgency: "high", actions: [], asks: [], intent: "x" }));
      const phishingCtx: EmailContext = {
        subject: "Urgent action required",
        from: "billing@paypal-verify.ru",
        fromDisplayName: "billing@paypal.com",
        body: "Verify your account immediately.",
      };
      await classifyEmail(phishingCtx, settings);
      expect(sendChat).toHaveBeenCalledTimes(1);
    });
  });
});
