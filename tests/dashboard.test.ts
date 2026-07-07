import { describe, expect, it, vi } from "vitest";
import { loadDashboard, formatTime, NEEDS_REPLY_CAP, CATEGORY_SCAN_CAP, UNCATEGORIZED } from "../src/taskpane/dashboard";
import type { MailboxAdapter, EmailSummary, CalendarEvent } from "../src/taskpane/mailbox-adapter";

function email(id: string, categories: string[] = [], isRead = false): EmailSummary {
  return { id, subject: `s${id}`, from: `f${id}@x.com`, receivedAt: "2026-07-06T09:00:00Z", isRead, preview: "p", categories };
}

function event(id: string): CalendarEvent {
  return { id, subject: `e${id}`, start: "2026-07-06T10:00:00Z", end: "2026-07-06T11:00:00Z", organizer: "o@x.com", location: "Room" };
}

function fakeAdapter(over: Partial<Record<keyof MailboxAdapter, unknown>> = {}): MailboxAdapter {
  const base: Partial<MailboxAdapter> = {
    type: "graph",
    listEmails: vi.fn(async (filter: string) => {
      if (filter === "unread") return [email("u1"), email("u2")];
      if (filter === "needs_reply") return [email("n1")];
      if (filter === "recent") return [email("r1", ["Invoice"]), email("r2", ["Invoice", "HR"]), email("r3", [])];
      return [];
    }),
    listCalendarEvents: vi.fn(async () => [event("c1")]),
  };
  return { ...base, ...over } as MailboxAdapter;
}

describe("loadDashboard", () => {
  it("loadDashboard_AllReadsSucceed_ReturnsAggregatedData", async () => {
    const data = await loadDashboard(fakeAdapter());
    expect(data.unreadCount).toBe(2);
    expect(data.needsReply.map((e) => e.id)).toEqual(["n1"]);
    expect(data.meetings.map((e) => e.id)).toEqual(["c1"]);
    expect(data.meetingsUnavailable).toBe(false);
  });

  it("loadDashboard_MixedCategories_SortsByCountDescWithUncategorizedBucket", async () => {
    const data = await loadDashboard(fakeAdapter());
    // Invoice x2, HR x1, Uncategorized x1 (r3 has none)
    expect(data.categories[0]).toEqual({ name: "Invoice", count: 2 });
    const names = data.categories.map((c) => c.name);
    expect(names).toContain("HR");
    expect(names).toContain(UNCATEGORIZED);
  });

  it("loadDashboard_UnreadReadFails_DegradesToZeroAndOtherMetricsSurvive", async () => {
    const adapter = fakeAdapter({
      listEmails: vi.fn(async (filter: string) => {
        if (filter === "unread") throw new Error("boom");
        if (filter === "needs_reply") return [email("n1")];
        if (filter === "recent") return [email("r1", ["A"])];
        return [];
      }),
    });
    const data = await loadDashboard(adapter);
    expect(data.unreadCount).toBe(0);
    expect(data.needsReply.map((e) => e.id)).toEqual(["n1"]);
    expect(data.categories).toEqual([{ name: "A", count: 1 }]);
  });

  it("loadDashboard_CalendarNeedsGraph_SetsMeetingsUnavailable", async () => {
    const adapter = fakeAdapter({
      listCalendarEvents: vi.fn(async () => {
        throw new Error("Calendar requires Graph (Exchange Online).");
      }),
    });
    const data = await loadDashboard(adapter);
    expect(data.meetingsUnavailable).toBe(true);
    expect(data.meetings).toEqual([]);
  });

  it("loadDashboard_NeedsReplyExceedsCap_TruncatesToCap", async () => {
    const many = Array.from({ length: NEEDS_REPLY_CAP + 5 }, (_, i) => email(`n${i}`));
    const adapter = fakeAdapter({
      listEmails: vi.fn(async (filter: string) => (filter === "needs_reply" ? many : [])),
    });
    const data = await loadDashboard(adapter);
    expect(data.needsReply).toHaveLength(NEEDS_REPLY_CAP);
  });

  it("loadDashboard_RecentScanExceedsCap_TalliesOnlyUpToCap", async () => {
    const many = Array.from({ length: CATEGORY_SCAN_CAP + 10 }, (_, i) => email(`r${i}`, ["X"]));
    const adapter = fakeAdapter({
      listEmails: vi.fn(async (filter: string) => (filter === "recent" ? many : [])),
    });
    const data = await loadDashboard(adapter);
    expect(data.categories).toEqual([{ name: "X", count: CATEGORY_SCAN_CAP }]);
  });
});

describe("formatTime", () => {
  it("formatTime_ValidIsoString_ReturnsHourMinuteString", () => {
    const result = formatTime("2026-07-06T09:30:00Z");
    expect(result).toMatch(/\d{1,2}:\d{2}/);
  });

  it("formatTime_InvalidIsoString_ReturnsEmptyString", () => {
    expect(formatTime("not-a-date")).toBe("");
  });

  it("formatTime_EmptyString_ReturnsEmptyString", () => {
    expect(formatTime("")).toBe("");
  });
});
