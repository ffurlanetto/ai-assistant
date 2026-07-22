import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { addDailyTokens, getDailyTokens, USAGE_KEY } from "../src/taskpane/usage-store";

describe("usage store", () => {
  beforeEach(() => localStorage.clear());
  afterEach(() => {
    vi.restoreAllMocks();
    vi.useRealTimers();
  });

  it("GetDailyTokens_WhenNoStorage_ReturnsZero", () => {
    expect(getDailyTokens()).toBe(0);
  });

  it("AddDailyTokens_ThenGet_RoundTripsTheTotal", () => {
    addDailyTokens(120);
    expect(getDailyTokens()).toBe(120);
  });

  it("AddDailyTokens_CalledMultipleTimes_AccumulatesAcrossCalls", () => {
    addDailyTokens(100);
    addDailyTokens(50);
    const total = addDailyTokens(25);
    expect(total).toBe(175);
    expect(getDailyTokens()).toBe(175);
  });

  it("AddDailyTokens_WhenDateRolledOver_ResetsBeforeAdding", () => {
    vi.useFakeTimers();
    vi.setSystemTime(new Date("2026-07-20T10:00:00Z"));
    addDailyTokens(500);
    expect(getDailyTokens()).toBe(500);

    vi.setSystemTime(new Date("2026-07-21T10:00:00Z"));
    expect(getDailyTokens()).toBe(0); // yesterday's total reads as stale, not carried over

    const total = addDailyTokens(30);
    expect(total).toBe(30);
    expect(getDailyTokens()).toBe(30);
  });

  it("AddDailyTokens_WithZeroTokens_IsNoOpAndReturnsCurrentTotal", () => {
    addDailyTokens(40);
    const total = addDailyTokens(0);
    expect(total).toBe(40);
    expect(getDailyTokens()).toBe(40);
  });

  it("AddDailyTokens_WithNegativeTokens_IsNoOpAndReturnsCurrentTotal", () => {
    addDailyTokens(40);
    const total = addDailyTokens(-10);
    expect(total).toBe(40);
    expect(getDailyTokens()).toBe(40);
  });

  it("GetDailyTokens_WhenStorageCorrupt_ReturnsZero", () => {
    localStorage.setItem(USAGE_KEY, "{not json");
    expect(getDailyTokens()).toBe(0);
  });

  it("GetDailyTokens_WhenStoredShapeIsInvalid_ReturnsZero", () => {
    localStorage.setItem(USAGE_KEY, JSON.stringify({ date: "2026-07-21" })); // missing totalTokens
    expect(getDailyTokens()).toBe(0);
  });

  it("GetDailyTokens_WhenLocalStorageGetThrows_ReturnsZero", () => {
    vi.spyOn(Storage.prototype, "getItem").mockImplementation(() => {
      throw new Error("QuotaExceeded");
    });
    expect(getDailyTokens()).toBe(0);
  });

  it("AddDailyTokens_WhenLocalStorageSetThrows_SwallowsErrorAndStillReturnsTotal", () => {
    vi.spyOn(Storage.prototype, "setItem").mockImplementation(() => {
      throw new Error("QuotaExceeded");
    });
    expect(() => addDailyTokens(10)).not.toThrow();
    expect(addDailyTokens(10)).toBe(10);
  });
});
