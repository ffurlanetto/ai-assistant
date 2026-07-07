import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
  ConversationRecord,
  deleteConversation,
  deriveTitle,
  HISTORY_KEY,
  listConversations,
  loadConversation,
  saveConversation,
  MAX_CONVERSATIONS,
} from "../src/taskpane/history";

function record(id: string, updatedAt: number, title = "t"): ConversationRecord {
  return { id, title, createdAt: updatedAt, updatedAt, messages: [], displayMessages: [] };
}

describe("history store", () => {
  beforeEach(() => localStorage.clear());
  afterEach(() => vi.restoreAllMocks());

  it("SaveConversation_ThenLoad_RoundTripsTheRecord", () => {
    const r = record("a", 100, "Hello");
    saveConversation(r);
    expect(loadConversation("a")).toEqual(r);
  });

  it("SaveConversation_WithExistingId_UpdatesInPlace", () => {
    saveConversation(record("a", 100));
    saveConversation(record("a", 200, "updated"));
    expect(listConversations()).toHaveLength(1);
    expect(loadConversation("a")?.title).toBe("updated");
  });

  it("ListConversations_ReturnsNewestFirstByUpdatedAt", () => {
    saveConversation(record("old", 100));
    saveConversation(record("new", 300));
    saveConversation(record("mid", 200));
    expect(listConversations().map((c) => c.id)).toEqual(["new", "mid", "old"]);
  });

  it("SaveConversation_WhenOverCap_PrunesOldestByUpdatedAt", () => {
    for (let i = 0; i < MAX_CONVERSATIONS + 5; i++) {
      saveConversation(record(`id-${i}`, i));
    }
    const all = listConversations();
    expect(all).toHaveLength(MAX_CONVERSATIONS);
    expect(all.some((c) => c.id === "id-0")).toBe(false); // oldest pruned
    expect(all.some((c) => c.id === `id-${MAX_CONVERSATIONS + 4}`)).toBe(true);
  });

  it("DeleteConversation_RemovesOnlyThatRecord", () => {
    saveConversation(record("a", 100));
    saveConversation(record("b", 200));
    deleteConversation("a");
    expect(loadConversation("a")).toBeNull();
    expect(loadConversation("b")).not.toBeNull();
  });

  it("ListConversations_WhenStorageCorrupt_ReturnsEmptyArray", () => {
    localStorage.setItem(HISTORY_KEY, "{not json");
    expect(listConversations()).toEqual([]);
  });

  it("DeriveTitle_WhenLong_TrimsAndTruncatesTo60Chars", () => {
    const long = "x".repeat(100);
    const title = deriveTitle(`  ${long}  `);
    expect(title.length).toBeLessThanOrEqual(61); // 60 + ellipsis tolerance
    expect(title.startsWith("x")).toBe(true);
  });

  it("DeriveTitle_WhenEmpty_ReturnsFallback", () => {
    expect(deriveTitle("   ")).toBe("New conversation");
  });

  it("ListConversations_WhenLocalStorageGetThrows_ReturnsEmptyArray", () => {
    vi.spyOn(Storage.prototype, "getItem").mockImplementation(() => {
      throw new Error("QuotaExceeded");
    });
    expect(listConversations()).toEqual([]);
  });

  it("SaveConversation_WhenLocalStorageSetThrows_SwallowsError", () => {
    vi.spyOn(Storage.prototype, "setItem").mockImplementation(() => {
      throw new Error("QuotaExceeded");
    });
    const r = record("a", 100, "Hello");
    expect(() => saveConversation(r)).not.toThrow();
  });

  it("ListConversations_WhenStoredJsonIsNotArray_ReturnsEmptyArray", () => {
    localStorage.setItem(HISTORY_KEY, "{}");
    expect(listConversations()).toEqual([]);
  });

  it("DeriveTitle_WhenShort_ReturnsUnchanged", () => {
    expect(deriveTitle("Quick question")).toBe("Quick question");
  });
});
