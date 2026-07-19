import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
  createTask,
  deleteTask,
  isOverdue,
  loadTasks,
  newTaskId,
  setGraphTaskId,
  TASKS_KEY,
  toggleTaskDone,
  updateTaskDueDate,
  updateTaskTitle,
  type FollowUpTask,
} from "../src/taskpane/tasks";

const email = { subject: "Invoice", from: "billing@x.com" };

describe("tasks store", () => {
  beforeEach(() => localStorage.clear());
  afterEach(() => vi.restoreAllMocks());

  it("createTask_NewTask_PersistsWithDoneFalse", () => {
    const t = createTask({ title: "Pay invoice", email });
    expect(t.done).toBe(false);
    expect(t.id).toBeTruthy();
    expect(loadTasks()).toHaveLength(1);
    expect(loadTasks()[0].title).toBe("Pay invoice");
  });

  it("loadTasks_EmptyStorage_ReturnsEmptyArray", () => {
    expect(loadTasks()).toEqual([]);
  });

  it("loadTasks_CorruptJson_ReturnsEmptyArray", () => {
    localStorage.setItem(TASKS_KEY, "{not valid json");
    expect(loadTasks()).toEqual([]);
  });

  it("loadTasks_NonArrayJson_ReturnsEmptyArray", () => {
    localStorage.setItem(TASKS_KEY, JSON.stringify({ not: "an array" }));
    expect(loadTasks()).toEqual([]);
  });

  it("loadTasks_WhenGetItemThrows_ReturnsEmptyArray", () => {
    vi.spyOn(Storage.prototype, "getItem").mockImplementation(() => {
      throw new Error("blocked");
    });
    expect(loadTasks()).toEqual([]);
  });

  it("createTask_WhenSetItemThrows_DoesNotThrow", () => {
    vi.spyOn(Storage.prototype, "setItem").mockImplementation(() => {
      throw new Error("quota");
    });
    expect(() => createTask({ title: "x", email })).not.toThrow();
  });

  it("toggleTaskDone_TogglesStatus", () => {
    const t = createTask({ title: "x", email });
    expect(toggleTaskDone(t.id)[0].done).toBe(true);
    expect(toggleTaskDone(t.id)[0].done).toBe(false);
  });

  it("updateTaskTitle_ChangesTitle", () => {
    const t = createTask({ title: "old", email });
    expect(updateTaskTitle(t.id, "new")[0].title).toBe("new");
  });

  it("updateTaskDueDate_SetsAndClears", () => {
    const t = createTask({ title: "x", email });
    expect(updateTaskDueDate(t.id, "2026-07-10")[0].dueDate).toBe("2026-07-10");
    expect(updateTaskDueDate(t.id, undefined)[0].dueDate).toBeUndefined();
  });

  it("deleteTask_RemovesById", () => {
    const t = createTask({ title: "x", email });
    expect(deleteTask(t.id)).toEqual([]);
  });

  it("isOverdue_PastDueAndNotDone_ReturnsTrue", () => {
    const task: FollowUpTask = {
      id: "1",
      title: "x",
      dueDate: "2020-01-01",
      email,
      done: false,
      createdAt: 0,
    };
    expect(isOverdue(task, new Date("2026-07-06"))).toBe(true);
  });

  it("isOverdue_FutureDue_ReturnsFalse", () => {
    const task: FollowUpTask = {
      id: "1",
      title: "x",
      dueDate: "2999-01-01",
      email,
      done: false,
      createdAt: 0,
    };
    expect(isOverdue(task, new Date("2026-07-06"))).toBe(false);
  });

  it("isOverdue_PastDueButDone_ReturnsFalse", () => {
    const task: FollowUpTask = {
      id: "1",
      title: "x",
      dueDate: "2020-01-01",
      email,
      done: true,
      createdAt: 0,
    };
    expect(isOverdue(task, new Date("2026-07-06"))).toBe(false);
  });

  it("isOverdue_NoDueDate_ReturnsFalse", () => {
    const task: FollowUpTask = { id: "1", title: "x", email, done: false, createdAt: 0 };
    expect(isOverdue(task, new Date("2026-07-06"))).toBe(false);
  });

  it("newTaskId_ReturnsUniqueValues", () => {
    expect(newTaskId()).not.toBe(newTaskId());
  });

  it("toggleTaskDone_WithOtherTasks_LeavesNonMatchingUnchanged", () => {
    const a = createTask({ title: "a", email });
    const b = createTask({ title: "b", email });
    const next = toggleTaskDone(b.id);
    expect(next.find((t) => t.id === a.id)!.done).toBe(false);
    expect(next.find((t) => t.id === b.id)!.done).toBe(true);
  });

  it("deleteTask_WithOtherTasks_RemovesOnlyMatching", () => {
    const a = createTask({ title: "a", email });
    const b = createTask({ title: "b", email });
    const next = deleteTask(a.id);
    expect(next).toHaveLength(1);
    expect(next[0].id).toBe(b.id);
  });

  it("loadTasks_WhenGetItemThrowsNonError_ReturnsEmptyArray", () => {
    vi.spyOn(Storage.prototype, "getItem").mockImplementation(() => {
      throw "blocked";
    });
    expect(loadTasks()).toEqual([]);
  });

  it("createTask_WhenSetItemThrowsNonError_DoesNotThrow", () => {
    vi.spyOn(Storage.prototype, "setItem").mockImplementation(() => {
      throw "quota";
    });
    expect(() => createTask({ title: "x", email })).not.toThrow();
  });

  it("createTask_NewTask_HasNoGraphTaskIdByDefault", () => {
    const t = createTask({ title: "x", email });
    expect(t.graphTaskId).toBeUndefined();
  });

  it("setGraphTaskId_ExistingTask_UpdatesGraphTaskIdAndPersists", () => {
    const t = createTask({ title: "x", email });
    const next = setGraphTaskId(t.id, "todo-123");
    expect(next.find((task) => task.id === t.id)!.graphTaskId).toBe("todo-123");
    expect(loadTasks().find((task) => task.id === t.id)!.graphTaskId).toBe("todo-123");
  });

  it("setGraphTaskId_UnknownId_LeavesOtherTasksUnchanged", () => {
    const a = createTask({ title: "a", email });
    const before = setGraphTaskId(a.id, "todo-a").find((task) => task.id === a.id)!;
    const after = setGraphTaskId("unknown-id", "todo-x").find((task) => task.id === a.id)!;
    expect(after).toEqual(before);
  });

  it("setGraphTaskId_CalledWithUndefined_ClearsIt", () => {
    const t = createTask({ title: "x", email });
    setGraphTaskId(t.id, "todo-123");
    const next = setGraphTaskId(t.id, undefined);
    expect(next.find((task) => task.id === t.id)!.graphTaskId).toBeUndefined();
  });
});
