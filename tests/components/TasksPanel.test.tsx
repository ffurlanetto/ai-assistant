import React from "react";
import { describe, expect, it, vi } from "vitest";
import { fireEvent, render, screen } from "@testing-library/react";
import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { TasksPanel } from "../../src/taskpane/components/TasksPanel";
import type { FollowUpTask } from "../../src/taskpane/tasks";

const wrap = (ui: React.ReactElement) =>
  render(<FluentProvider theme={webLightTheme}>{ui}</FluentProvider>);

const email = { subject: "Invoice", from: "billing@x.com" };
const openTask: FollowUpTask = { id: "open1", title: "Do this", email, done: false, createdAt: 2 };
const doneTask: FollowUpTask = { id: "done1", title: "Did this", email, done: true, createdAt: 1 };
const overdueTask: FollowUpTask = {
  id: "od1",
  title: "Late",
  dueDate: "2020-01-01",
  email,
  done: false,
  createdAt: 3,
};

function props(over = {}) {
  return {
    tasks: [] as FollowUpTask[],
    canAddFromEmail: true,
    defaultNewTitle: "Re: Invoice",
    graphConnected: false,
    onAdd: vi.fn(),
    onToggleDone: vi.fn(),
    onUpdateTitle: vi.fn(),
    onUpdateDueDate: vi.fn(),
    onDelete: vi.fn(),
    onClose: vi.fn(),
    ...over,
  };
}

describe("TasksPanel", () => {
  it("TasksPanel_NoTasks_ShowsEmptyState", () => {
    wrap(<TasksPanel {...props()} />);
    expect(screen.getByText(/no tasks yet/i)).not.toBeNull();
  });

  it("TasksPanel_WithTasks_RendersTitles", () => {
    wrap(<TasksPanel {...props({ tasks: [openTask, doneTask] })} />);
    expect(screen.getByDisplayValue("Do this")).not.toBeNull();
    expect(screen.getByDisplayValue("Did this")).not.toBeNull();
  });

  it("TasksPanel_OverdueTask_ShowsOverdueBadge", () => {
    wrap(<TasksPanel {...props({ tasks: [overdueTask] })} />);
    expect(screen.getByText(/overdue/i)).not.toBeNull();
  });

  it("TasksPanel_ToggleCheckbox_FiresOnToggleDone", () => {
    const p = props({ tasks: [openTask] });
    wrap(<TasksPanel {...p} />);
    fireEvent.click(screen.getByRole("checkbox"));
    expect(p.onToggleDone).toHaveBeenCalledWith("open1");
  });

  it("TasksPanel_EditTitle_FiresOnUpdateTitle", () => {
    const p = props({ tasks: [openTask] });
    wrap(<TasksPanel {...p} />);
    fireEvent.change(screen.getByDisplayValue("Do this"), { target: { value: "Changed" } });
    expect(p.onUpdateTitle).toHaveBeenCalledWith("open1", "Changed");
  });

  it("TasksPanel_DeleteClicked_FiresOnDelete", () => {
    const p = props({ tasks: [openTask] });
    wrap(<TasksPanel {...p} />);
    fireEvent.click(screen.getByRole("button", { name: /delete do this/i }));
    expect(p.onDelete).toHaveBeenCalledWith("open1");
  });

  it("TasksPanel_AddWithEmail_FiresOnAddWithDefaultTitle", () => {
    const p = props();
    wrap(<TasksPanel {...p} />);
    fireEvent.click(screen.getByRole("button", { name: /add task/i }));
    expect(p.onAdd).toHaveBeenCalledWith("Re: Invoice");
  });

  it("TasksPanel_NoEmailOpen_AddDisabled", () => {
    const p = props({ canAddFromEmail: false, defaultNewTitle: "" });
    wrap(<TasksPanel {...p} />);
    expect(screen.getByRole("button", { name: /add task/i })).toBeDisabled();
  });

  it("TasksPanel_CloseClicked_FiresOnClose", () => {
    const p = props();
    wrap(<TasksPanel {...p} />);
    fireEvent.click(screen.getByRole("button", { name: /close tasks/i }));
    expect(p.onClose).toHaveBeenCalled();
  });

  it("TasksPanel_TaskWithoutGraphTaskId_ShowsNotSyncedBadgeWhenGraphConnected", () => {
    wrap(<TasksPanel {...props({ tasks: [openTask], graphConnected: true })} />);
    expect(screen.getByText(/not synced/i)).not.toBeNull();
  });

  it("TasksPanel_TaskWithoutGraphTaskId_HidesBadgeWhenNotGraphConnected", () => {
    wrap(<TasksPanel {...props({ tasks: [openTask], graphConnected: false })} />);
    expect(screen.queryByText(/not synced/i)).toBeNull();
  });

  it("TasksPanel_TaskWithGraphTaskId_HidesNotSyncedBadgeEvenWhenGraphConnected", () => {
    const synced = { ...openTask, graphTaskId: "todo-1" };
    wrap(<TasksPanel {...props({ tasks: [synced], graphConnected: true })} />);
    expect(screen.queryByText(/not synced/i)).toBeNull();
  });
});
