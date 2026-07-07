import { describe, expect, it, vi, beforeEach } from "vitest";
import { classifyEmail, MAX_ASKS, MAX_INTENT_CHARS } from "../src/taskpane/insights";
import type { EmailContext } from "../src/taskpane/office-mail";
import type { AddinSettings } from "../src/taskpane/settings";

vi.mock("../src/taskpane/ai-client", () => ({ sendChat: vi.fn() }));
import { sendChat } from "../src/taskpane/ai-client";

const settings: AddinSettings = { baseUrl: "https://api.x.com/v1", apiKey: "k", model: "m", graphClientId: "", autoAnalyze: false };
const ctx: EmailContext = { subject: "Invoice due", from: "billing@x.com", body: "Please pay by Friday." };

function reply(content: string) {
  vi.mocked(sendChat).mockResolvedValue({ content, tool_calls: [] });
}

describe("classifyEmail", () => {
  beforeEach(() => vi.clearAllMocks());

  it("classifyEmail_ValidJson_ReturnsTypedInsight", async () => {
    reply(JSON.stringify({ urgency: "high", actions: ["reply"], asks: ["pay by Friday"], intent: "Wants payment" }));
    const r = await classifyEmail(ctx, settings);
    expect(r).toEqual({ urgency: "high", actions: ["reply"], asks: ["pay by Friday"], intent: "Wants payment" });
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
    await expect(classifyEmail(ctx, settings)).rejects.toThrow("Could not analyze this email.");
  });

  it("classifyEmail_NonObjectShape_ThrowsClearError", async () => {
    reply(JSON.stringify(["array", "not", "object"]));
    await expect(classifyEmail(ctx, settings)).rejects.toThrow("Could not analyze this email.");
  });

  it("classifyEmail_MissingOrNonArrayFields_CoerceToDefaults", async () => {
    reply(JSON.stringify({ urgency: "low", actions: "reply", asks: 42, intent: 7 }));
    const r = await classifyEmail(ctx, settings);
    expect(r).toEqual({ urgency: "low", actions: [], asks: [], intent: "" });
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
});
