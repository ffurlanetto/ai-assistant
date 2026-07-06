import React from "react";
import { describe, expect, it, vi } from "vitest";
import { fireEvent, render, screen } from "@testing-library/react";
import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { DashboardPanel } from "../../src/taskpane/components/DashboardPanel";
import type { DashboardData } from "../../src/taskpane/dashboard";

const wrap = (ui: React.ReactElement) =>
  render(<FluentProvider theme={webLightTheme}>{ui}</FluentProvider>);

function data(over: Partial<DashboardData> = {}): DashboardData {
  return {
    unreadCount: 3,
    needsReply: [
      { id: "n1", subject: "Please reply", from: "boss@x.com", receivedAt: "", isRead: false, preview: "", categories: [] },
    ],
    meetings: [
      { id: "c1", subject: "Standup", start: "2026-07-06T10:00:00Z", end: "2026-07-06T10:15:00Z", organizer: "o@x.com", location: "Room" },
    ],
    categories: [{ name: "Invoice", count: 2 }],
    meetingsUnavailable: false,
    ...over,
  };
}

function props(over = {}) {
  return {
    data: data(),
    loading: false,
    summary: null as string | null,
    summaryState: "idle" as const,
    onSummarize: vi.fn(),
    onClose: vi.fn(),
    ...over,
  };
}

describe("DashboardPanel", () => {
  it("DashboardPanel_WithData_RendersMetrics", () => {
    wrap(<DashboardPanel {...props()} />);
    expect(screen.getByText("3")).not.toBeNull();
    expect(screen.getByText("Please reply")).not.toBeNull();
    expect(screen.getByText(/Standup/)).not.toBeNull();
    expect(screen.getByText("Invoice")).not.toBeNull();
  });

  it("DashboardPanel_MeetingsUnavailable_ShowsGraphHint", () => {
    wrap(<DashboardPanel {...props({ data: data({ meetings: [], meetingsUnavailable: true }) })} />);
    expect(screen.getByText(/requires Graph/i)).not.toBeNull();
  });

  it("DashboardPanel_ZeroUnread_ShowsEmptyState", () => {
    wrap(<DashboardPanel {...props({ data: data({ needsReply: [] }) })} />);
    expect(screen.getByText(/nothing awaiting a reply/i)).not.toBeNull();
  });

  it("DashboardPanel_NoCategories_ShowsEmptyState", () => {
    wrap(<DashboardPanel {...props({ data: data({ categories: [] }) })} />);
    expect(screen.getByText(/no categories/i)).not.toBeNull();
  });

  it("DashboardPanel_SummarizeClicked_FiresOnSummarize", () => {
    const p = props();
    wrap(<DashboardPanel {...p} />);
    fireEvent.click(screen.getByRole("button", { name: /summarize my day/i }));
    expect(p.onSummarize).toHaveBeenCalled();
  });

  it("DashboardPanel_SummaryLoading_ShowsSpinner", () => {
    wrap(<DashboardPanel {...props({ summaryState: "loading" })} />);
    expect(screen.getByText(/summarizing/i)).not.toBeNull();
  });

  it("DashboardPanel_SummaryError_ShowsMessageBar", () => {
    wrap(<DashboardPanel {...props({ summaryState: "error" })} />);
    expect(screen.getByText(/couldn't generate/i)).not.toBeNull();
  });

  it("DashboardPanel_WithSummary_RendersSummaryText", () => {
    wrap(<DashboardPanel {...props({ summary: "You have 3 unread." })} />);
    expect(screen.getByText("You have 3 unread.")).not.toBeNull();
  });

  it("DashboardPanel_CloseClicked_FiresOnClose", () => {
    const p = props();
    wrap(<DashboardPanel {...p} />);
    fireEvent.click(screen.getByRole("button", { name: /close/i }));
    expect(p.onClose).toHaveBeenCalled();
  });

  it("DashboardPanel_Loading_ShowsLoadingSpinner", () => {
    wrap(<DashboardPanel {...props({ loading: true })} />);
    expect(screen.getByText(/loading dashboard/i)).not.toBeNull();
  });
});
