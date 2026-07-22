import React from "react";
import { describe, expect, it, vi } from "vitest";
import { fireEvent, render, screen } from "@testing-library/react";
import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { HistoryPanel } from "../../src/taskpane/components/HistoryPanel";
import type { ConversationRecord } from "../../src/taskpane/history";

const wrap = (ui: React.ReactElement) =>
  render(<FluentProvider theme={webLightTheme}>{ui}</FluentProvider>);

const convos: ConversationRecord[] = [
  { id: "a", title: "First chat", createdAt: 1, updatedAt: 2, messages: [], displayMessages: [] },
];

function props(overrides = {}) {
  return {
    conversations: convos,
    activeId: "a",
    onResume: vi.fn(),
    onDelete: vi.fn(),
    onNew: vi.fn(),
    onClose: vi.fn(),
    onExport: vi.fn(),
    ...overrides,
  };
}

describe("HistoryPanel", () => {
  it("HistoryPanel_WithConversations_RendersTitles", () => {
    wrap(<HistoryPanel {...props()} />);
    expect(screen.getByText("First chat")).not.toBeNull();
  });

  it("HistoryPanel_WhenEmpty_ShowsEmptyState", () => {
    wrap(<HistoryPanel {...props({ conversations: [] })} />);
    expect(screen.getByText(/no conversations yet/i)).not.toBeNull();
  });

  it("HistoryPanel_WhenRowClicked_CallsOnResume", () => {
    const p = props();
    wrap(<HistoryPanel {...p} />);
    fireEvent.click(screen.getByText("First chat"));
    expect(p.onResume).toHaveBeenCalledWith("a");
  });

  it("HistoryPanel_WhenDeleteClicked_CallsOnDelete", () => {
    const p = props();
    wrap(<HistoryPanel {...p} />);
    fireEvent.click(screen.getByRole("button", { name: /delete first chat/i }));
    expect(p.onDelete).toHaveBeenCalledWith("a");
  });

  it("HistoryPanel_WhenNewClicked_CallsOnNew", () => {
    const p = props();
    wrap(<HistoryPanel {...p} />);
    fireEvent.click(screen.getByRole("button", { name: /new conversation/i }));
    expect(p.onNew).toHaveBeenCalled();
  });

  it("HistoryPanel_WhenExportClicked_CallsOnExport", () => {
    const p = props();
    wrap(<HistoryPanel {...p} />);
    fireEvent.click(screen.getByRole("button", { name: /export history/i }));
    expect(p.onExport).toHaveBeenCalled();
  });

  it("HistoryPanel_WithSensitivityLabel_RendersBadge", () => {
    wrap(<HistoryPanel {...props({ sensitivityLabel: "Confidential" })} />);
    expect(screen.getByText("Confidential")).not.toBeNull();
  });

  it("HistoryPanel_WithoutSensitivityLabel_OmitsBadge", () => {
    wrap(<HistoryPanel {...props({ sensitivityLabel: null })} />);
    expect(screen.queryByText("Confidential")).toBeNull();
  });
});
