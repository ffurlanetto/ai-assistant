import { describe, expect, it, vi, beforeEach } from "vitest";
import { renderHook, act, waitFor } from "@testing-library/react";
import { useEmailInsight } from "../src/taskpane/use-email-insight";
import type { EmailContext } from "../src/taskpane/office-mail";
import type { AddinSettings } from "../src/taskpane/settings";

vi.mock("../src/taskpane/insights", () => ({ classifyEmail: vi.fn() }));
import { classifyEmail } from "../src/taskpane/insights";

const settings: AddinSettings = {
  baseUrl: "https://api.x.com/v1",
  apiKey: "k",
  model: "m",
  graphClientId: "",
  autoAnalyze: false,
  purviewFilterEnabled: false,
};
const ctx: EmailContext = { subject: "S", from: "a@x.com", body: "B" };
const insight = { urgency: "normal" as const, actions: [], asks: [], intent: "i" };

describe("useEmailInsight", () => {
  beforeEach(() => vi.clearAllMocks());

  it("useEmailInsight_AutoAnalyzeOn_ClassifiesOnContext", async () => {
    vi.mocked(classifyEmail).mockResolvedValue(insight);
    const { result } = renderHook(() => useEmailInsight(ctx, settings, true));
    await waitFor(() => expect(result.current.insight).toEqual(insight));
    expect(classifyEmail).toHaveBeenCalledTimes(1);
  });

  it("useEmailInsight_AutoAnalyzeOff_DoesNotClassify", async () => {
    renderHook(() => useEmailInsight(ctx, settings, false));
    await new Promise((r) => setTimeout(r, 10));
    expect(classifyEmail).not.toHaveBeenCalled();
  });

  it("useEmailInsight_CacheHit_DoesNotCallClassifyAgain", async () => {
    vi.mocked(classifyEmail).mockResolvedValue(insight);
    const { result, rerender } = renderHook(({ c }) => useEmailInsight(c, settings, true), { initialProps: { c: ctx } });
    await waitFor(() => expect(result.current.insight).toEqual(insight));
    // same identity email re-opened (new object, same from+subject)
    rerender({ c: { subject: "S", from: "a@x.com", body: "B" } });
    await new Promise((r) => setTimeout(r, 10));
    expect(classifyEmail).toHaveBeenCalledTimes(1);
  });

  it("useEmailInsight_Refresh_ForcesReclassify", async () => {
    vi.mocked(classifyEmail).mockResolvedValue(insight);
    const { result } = renderHook(() => useEmailInsight(ctx, settings, true));
    await waitFor(() => expect(result.current.insight).toEqual(insight));
    act(() => result.current.refresh());
    await waitFor(() => expect(classifyEmail).toHaveBeenCalledTimes(2));
  });

  it("useEmailInsight_ClassifyRejects_SetsErrorState", async () => {
    vi.mocked(classifyEmail).mockRejectedValue(new Error("boom"));
    const { result } = renderHook(() => useEmailInsight(ctx, settings, true));
    await waitFor(() => expect(result.current.state).toBe("error"));
  });

  it("useEmailInsight_NoContext_IsNoOp", async () => {
    renderHook(() => useEmailInsight(null, settings, true));
    await new Promise((r) => setTimeout(r, 10));
    expect(classifyEmail).not.toHaveBeenCalled();
  });

  it("useEmailInsight_ManualAnalyze_ClassifiesCurrentContext", async () => {
    vi.mocked(classifyEmail).mockResolvedValue(insight);
    const { result } = renderHook(() => useEmailInsight(ctx, settings, false));
    act(() => result.current.analyze());
    await waitFor(() => expect(result.current.insight).toEqual(insight));
    expect(classifyEmail).toHaveBeenCalledTimes(1);
  });
});
