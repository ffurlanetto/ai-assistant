# Axis 2 (v1) — Follow-up Tasks Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Turn the currently-open email into a persisted follow-up task (editable title, optional due date, subject+sender snapshot, done/undone), managed in a dedicated Tasks panel and creatable in one click from the Email Insight banner.

**Architecture:** A pure boundary module (`tasks.ts`) owns a versioned `localStorage` store, mirroring `history.ts` exactly (private `readAll`/`writeAll`, exported CRUD). A presentational `TasksPanel` renders the list + add-from-email form. `EmailInsightBanner` gains one optional "Create task" button. `ChatPanel` wires a header entry + panel-swap + handlers — the same pattern already used for History and Dashboard.

**Tech Stack:** TypeScript · React 18 (hooks) · Fluent UI v9 (`@fluentui/react-components`, `@fluentui/react-icons`) · Vitest + React Testing Library.

## Global Constraints

- Fluent UI React **v9 only** — never v8. Wrap all test renders in `<FluentProvider theme={webLightTheme}>`.
- **No Office.js calls inside components.** `tasks.ts` touches only `localStorage`; the email snapshot arrives via props from `ChatPanel`'s existing `emailContext`.
- Storage: reuse the `history.ts` pattern — versioned key, `JSON` serialize, read/parse and write failures **swallowed and logged via `debugLog`, never thrown** (`loadTasks` returns `[]` on corrupt/absent storage).
- **Never log task content (subject/sender are PII).** `debugLog` receives only an error name, exactly as `history.ts` does.
- Invalid state never crashes: empty panel shows a friendly message; a failed save surfaces a Fluent `MessageBar`.
- Test naming `[Subject]_[Scenario]_[ExpectedResult]`. `tasks.ts` ≥ 80% branch coverage.
- Before every commit: `npm run test` (all pass), `npx tsc --noEmit` (zero errors), `npm run lint` (zero warnings). If lint flags formatting, run `npx prettier --write <files>` before committing.
- **Maintainability bar:** each new file small and single-purpose. `EmailInsightBanner` gains exactly one button; no task logic added to it. No orchestration added to `ChatPanel` beyond handlers + the panel-swap.

## File Structure

- `src/taskpane/tasks.ts` (create) — `FollowUpTask`, `TaskEmailSnapshot`, storage key, CRUD, `isOverdue`, `newTaskId`.
- `src/taskpane/components/TasksPanel.tsx` (create) — presentational panel (list + add form). No storage calls.
- `src/taskpane/components/EmailInsightBanner.tsx` (modify) — add optional `onCreateTask?` prop + one "Create task" button.
- `src/taskpane/components/ChatPanel.tsx` (modify) — `showTasks` state, header Tasks button, panel-swap, handlers, banner wiring.
- `vitest.config.mts` (modify) — add `src/taskpane/tasks.ts` to coverage `include`.
- Tests: `tests/tasks.test.ts` (create), `tests/components/TasksPanel.test.tsx` (create), `tests/components/EmailInsightBanner.test.tsx` (modify), `tests/components/ChatPanel.test.tsx` (modify).

---

## Task 1: `tasks.ts` storage boundary

**Files:**
- Create: `src/taskpane/tasks.ts`, `tests/tasks.test.ts`
- Modify: `vitest.config.mts` (coverage `include`)

**Interfaces:**
- Consumes: `debugLog` from `./debug`.
- Produces:
  - `interface TaskEmailSnapshot { subject: string; from: string }`
  - `interface FollowUpTask { id: string; title: string; dueDate?: string; email: TaskEmailSnapshot; done: boolean; createdAt: number }`
  - `const TASKS_KEY = "aiAssistant.tasks.v1"`
  - `function loadTasks(): FollowUpTask[]`
  - `function createTask(input: { title: string; dueDate?: string; email: TaskEmailSnapshot }): FollowUpTask`
  - `function toggleTaskDone(id: string): FollowUpTask[]`
  - `function updateTaskTitle(id: string, title: string): FollowUpTask[]`
  - `function updateTaskDueDate(id: string, dueDate: string | undefined): FollowUpTask[]`
  - `function deleteTask(id: string): FollowUpTask[]`
  - `function isOverdue(task: FollowUpTask, now?: Date): boolean`
  - `function newTaskId(): string`

- [ ] **Step 1: Write the failing tests**

Create `tests/tasks.test.ts`:

```typescript
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
  createTask,
  deleteTask,
  isOverdue,
  loadTasks,
  newTaskId,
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
    const task: FollowUpTask = { id: "1", title: "x", dueDate: "2020-01-01", email, done: false, createdAt: 0 };
    expect(isOverdue(task, new Date("2026-07-06"))).toBe(true);
  });

  it("isOverdue_FutureDue_ReturnsFalse", () => {
    const task: FollowUpTask = { id: "1", title: "x", dueDate: "2999-01-01", email, done: false, createdAt: 0 };
    expect(isOverdue(task, new Date("2026-07-06"))).toBe(false);
  });

  it("isOverdue_PastDueButDone_ReturnsFalse", () => {
    const task: FollowUpTask = { id: "1", title: "x", dueDate: "2020-01-01", email, done: true, createdAt: 0 };
    expect(isOverdue(task, new Date("2026-07-06"))).toBe(false);
  });

  it("isOverdue_NoDueDate_ReturnsFalse", () => {
    const task: FollowUpTask = { id: "1", title: "x", email, done: false, createdAt: 0 };
    expect(isOverdue(task, new Date("2026-07-06"))).toBe(false);
  });

  it("newTaskId_ReturnsUniqueValues", () => {
    expect(newTaskId()).not.toBe(newTaskId());
  });
});
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `npx vitest run tests/tasks.test.ts`
Expected: FAIL — `Cannot find module '../src/taskpane/tasks'`.

- [ ] **Step 3: Write the module**

Create `src/taskpane/tasks.ts`:

```typescript
import { debugLog } from "./debug";

export interface TaskEmailSnapshot {
  subject: string;
  from: string;
}

export interface FollowUpTask {
  id: string;
  title: string;
  /** ISO date (e.g. "2026-07-10"); optional. */
  dueDate?: string;
  /** Snapshot of the source email at creation; no received date (EmailContext lacks one). */
  email: TaskEmailSnapshot;
  done: boolean;
  /** ms epoch — also serves as the "captured on" date. */
  createdAt: number;
}

export const TASKS_KEY = "aiAssistant.tasks.v1";

/** Reads and parses the stored array; corrupt/absent storage → []. Never throws. */
function readAll(): FollowUpTask[] {
  let raw: string | null = null;
  try {
    raw = localStorage.getItem(TASKS_KEY);
  } catch (e) {
    debugLog("tasks:read-failed", e instanceof Error ? e.name : "unknown");
    return [];
  }
  if (!raw) return [];
  try {
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? (parsed as FollowUpTask[]) : [];
  } catch {
    return [];
  }
}

/** Persists best-effort; a quota/disabled-storage failure is logged, not thrown. */
function writeAll(tasks: FollowUpTask[]): void {
  try {
    localStorage.setItem(TASKS_KEY, JSON.stringify(tasks));
  } catch (e) {
    debugLog("tasks:write-failed", e instanceof Error ? e.name : "unknown");
  }
}

export function newTaskId(): string {
  return crypto.randomUUID();
}

/** All tasks, newest first by createdAt. */
export function loadTasks(): FollowUpTask[] {
  return readAll().sort((a, b) => b.createdAt - a.createdAt);
}

export function createTask(input: {
  title: string;
  dueDate?: string;
  email: TaskEmailSnapshot;
}): FollowUpTask {
  const task: FollowUpTask = {
    id: newTaskId(),
    title: input.title,
    dueDate: input.dueDate,
    email: input.email,
    done: false,
    createdAt: Date.now(),
  };
  writeAll([task, ...readAll()]);
  return task;
}

export function toggleTaskDone(id: string): FollowUpTask[] {
  const next = readAll().map((t) => (t.id === id ? { ...t, done: !t.done } : t));
  writeAll(next);
  return next;
}

export function updateTaskTitle(id: string, title: string): FollowUpTask[] {
  const next = readAll().map((t) => (t.id === id ? { ...t, title } : t));
  writeAll(next);
  return next;
}

export function updateTaskDueDate(id: string, dueDate: string | undefined): FollowUpTask[] {
  const next = readAll().map((t) => (t.id === id ? { ...t, dueDate } : t));
  writeAll(next);
  return next;
}

export function deleteTask(id: string): FollowUpTask[] {
  const next = readAll().filter((t) => t.id !== id);
  writeAll(next);
  return next;
}

/** Overdue = a due date set, not done, and strictly before today (date-only). */
export function isOverdue(task: FollowUpTask, now: Date = new Date()): boolean {
  if (!task.dueDate || task.done) return false;
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const due = new Date(`${task.dueDate}T00:00:00`);
  return due.getTime() < today.getTime();
}
```

- [ ] **Step 4: Add `tasks.ts` to coverage `include`**

In `vitest.config.mts`, add the line after `src/taskpane/insights.ts` in the coverage `include` array:

```typescript
        'src/taskpane/insights.ts',
        'src/taskpane/tasks.ts',
```

- [ ] **Step 5: Run tests + coverage to verify pass and ≥80% branches**

Run: `npx vitest run tests/tasks.test.ts --coverage`
Expected: PASS — all cases; `tasks.ts` ≥ 80% branches.

- [ ] **Step 6: Gates + commit**

```bash
npm run test && npx tsc --noEmit && npm run lint
git add src/taskpane/tasks.ts tests/tasks.test.ts vitest.config.mts
git commit -m "feat(tasks): local follow-up task store (localStorage boundary)"
```

---

## Task 2: `TasksPanel.tsx` presentational panel

**Files:**
- Create: `src/taskpane/components/TasksPanel.tsx`, `tests/components/TasksPanel.test.tsx`

**Interfaces:**
- Consumes: `FollowUpTask`, `isOverdue` from `../tasks`.
- Produces: `TasksPanel` with props
  ```typescript
  interface TasksPanelProps {
    tasks: FollowUpTask[];
    canAddFromEmail: boolean;
    defaultNewTitle: string;
    onAdd: (title: string) => void;
    onToggleDone: (id: string) => void;
    onUpdateTitle: (id: string, title: string) => void;
    onUpdateDueDate: (id: string, dueDate: string | undefined) => void;
    onDelete: (id: string) => void;
    onClose: () => void;
  }
  ```

- [ ] **Step 1: Write the failing tests**

Create `tests/components/TasksPanel.test.tsx`:

```typescript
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
const overdueTask: FollowUpTask = { id: "od1", title: "Late", dueDate: "2020-01-01", email, done: false, createdAt: 3 };

function props(over = {}) {
  return {
    tasks: [] as FollowUpTask[],
    canAddFromEmail: true,
    defaultNewTitle: "Re: Invoice",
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
});
```

- [ ] **Step 2: Run tests to verify they fail**

Run: `npx vitest run tests/components/TasksPanel.test.tsx`
Expected: FAIL — `Cannot find module '.../TasksPanel'`.

- [ ] **Step 3: Write the component**

Create `src/taskpane/components/TasksPanel.tsx`:

```tsx
import React, { useState } from "react";
import { Badge, Button, Checkbox, Input, Text } from "@fluentui/react-components";
import { AddRegular, DeleteRegular, DismissRegular } from "@fluentui/react-icons";
import { isOverdue, type FollowUpTask } from "../tasks";

interface TasksPanelProps {
  tasks: FollowUpTask[];
  canAddFromEmail: boolean;
  defaultNewTitle: string;
  onAdd: (title: string) => void;
  onToggleDone: (id: string) => void;
  onUpdateTitle: (id: string, title: string) => void;
  onUpdateDueDate: (id: string, dueDate: string | undefined) => void;
  onDelete: (id: string) => void;
  onClose: () => void;
}

/** Open tasks first, then done; each group newest-first by createdAt. */
function ordered(tasks: FollowUpTask[]): FollowUpTask[] {
  return [...tasks].sort((a, b) => {
    if (a.done !== b.done) return a.done ? 1 : -1;
    return b.createdAt - a.createdAt;
  });
}

export function TasksPanel({
  tasks,
  canAddFromEmail,
  defaultNewTitle,
  onAdd,
  onToggleDone,
  onUpdateTitle,
  onUpdateDueDate,
  onDelete,
  onClose,
}: TasksPanelProps) {
  const [newTitle, setNewTitle] = useState(defaultNewTitle);

  return (
    <div style={{ padding: 16, display: "flex", flexDirection: "column", gap: 12, height: "100%" }}>
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between" }}>
        <Text weight="semibold" size={400}>
          Tasks
        </Text>
        <Button appearance="subtle" icon={<DismissRegular />} aria-label="Close tasks" onClick={onClose} />
      </div>

      <div style={{ display: "flex", gap: 8 }}>
        <Input
          value={newTitle}
          placeholder="Task title"
          onChange={(_, d) => setNewTitle(d.value)}
          style={{ flex: 1 }}
          aria-label="New task title"
        />
        <Button
          appearance="primary"
          icon={<AddRegular />}
          disabled={!canAddFromEmail || newTitle.trim().length === 0}
          onClick={() => onAdd(newTitle.trim())}
        >
          Add task
        </Button>
      </div>

      {tasks.length === 0 ? (
        <Text size={200} style={{ opacity: 0.7 }}>
          No tasks yet.
        </Text>
      ) : (
        <div style={{ display: "flex", flexDirection: "column", gap: 6, overflowY: "auto" }}>
          {ordered(tasks).map((t) => (
            <div
              key={t.id}
              style={{ display: "flex", alignItems: "center", gap: 8, padding: "4px 0" }}
            >
              <Checkbox
                checked={t.done}
                onChange={() => onToggleDone(t.id)}
                aria-label={`Mark ${t.title} done`}
              />
              <div style={{ flex: 1, minWidth: 0, display: "flex", flexDirection: "column", gap: 2 }}>
                <Input
                  value={t.title}
                  onChange={(_, d) => onUpdateTitle(t.id, d.value)}
                  aria-label={`Task title ${t.title}`}
                  style={{ textDecoration: t.done ? "line-through" : "none" }}
                />
                <div style={{ display: "flex", alignItems: "center", gap: 6 }}>
                  <Input
                    type="date"
                    value={t.dueDate ?? ""}
                    onChange={(_, d) => onUpdateDueDate(t.id, d.value || undefined)}
                    aria-label={`Due date ${t.title}`}
                    size="small"
                  />
                  {isOverdue(t) && (
                    <Badge color="danger" appearance="tint" size="small">
                      Overdue
                    </Badge>
                  )}
                </div>
              </div>
              <Button
                appearance="subtle"
                size="small"
                icon={<DeleteRegular />}
                aria-label={`Delete ${t.title}`}
                onClick={() => onDelete(t.id)}
              />
            </div>
          ))}
        </div>
      )}
    </div>
  );
}
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `npx vitest run tests/components/TasksPanel.test.tsx`
Expected: PASS — all nine cases.

- [ ] **Step 5: Gates + commit**

```bash
npx prettier --write src/taskpane/components/TasksPanel.tsx tests/components/TasksPanel.test.tsx
npm run test && npx tsc --noEmit && npm run lint
git add src/taskpane/components/TasksPanel.tsx tests/components/TasksPanel.test.tsx
git commit -m "feat(tasks): presentational TasksPanel (list + add-from-email)"
```

---

## Task 3: `EmailInsightBanner` — "Create task" button

**Files:**
- Modify: `src/taskpane/components/EmailInsightBanner.tsx` (props interface + the with-insight render branch)
- Test: `tests/components/EmailInsightBanner.test.tsx`

**Interfaces:**
- Produces: `EmailInsightBannerProps` gains `onCreateTask?: () => void`. When present AND an insight is shown, a small "Create task" icon button appears next to Refresh and fires `onCreateTask`.

- [ ] **Step 1: Write the failing tests**

Add to `tests/components/EmailInsightBanner.test.tsx` (inside the existing `describe`, reusing its `wrap`, `insight`, and `props` helpers):

```typescript
  it("EmailInsightBanner_WithInsightAndOnCreateTask_ShowsCreateTaskButton", () => {
    wrap(<EmailInsightBanner {...props({ insight, onCreateTask: vi.fn() })} />);
    expect(screen.getByRole("button", { name: /create task/i })).not.toBeNull();
  });

  it("EmailInsightBanner_CreateTaskClicked_FiresOnCreateTask", () => {
    const onCreateTask = vi.fn();
    wrap(<EmailInsightBanner {...props({ insight, onCreateTask })} />);
    fireEvent.click(screen.getByRole("button", { name: /create task/i }));
    expect(onCreateTask).toHaveBeenCalled();
  });

  it("EmailInsightBanner_NoInsight_HidesCreateTaskButton", () => {
    wrap(<EmailInsightBanner {...props({ onCreateTask: vi.fn() })} />);
    expect(screen.queryByRole("button", { name: /create task/i })).toBeNull();
  });
```

> Note: the existing `props()` helper spreads `...over`, so passing `onCreateTask` through it works without changing the helper. `onCreateTask` is optional, so tests that omit it still type-check.

- [ ] **Step 2: Run tests to verify they fail**

Run: `npx vitest run tests/components/EmailInsightBanner.test.tsx -t "task"`
Expected: FAIL — no "Create task" button found.

- [ ] **Step 3: Add the prop and button**

In `src/taskpane/components/EmailInsightBanner.tsx` (use a 16px icon to match the banner's existing `*16Regular` icons):

Update the icon import line to add `Add16Regular`:

```tsx
import { ArrowClockwise16Regular, Sparkle16Regular, Add16Regular } from "@fluentui/react-icons";
```

Add the optional prop to the interface (after `onRefresh`):

```tsx
  onRefresh: () => void;
  onCreateTask?: () => void;
```

Add it to the destructured params:

```tsx
export function EmailInsightBanner({ insight, state, autoAnalyze, onAnalyze, onRefresh, onCreateTask }: EmailInsightBannerProps) {
```

In the final `return` (the with-insight branch), inside the header row `<div style={{ display: "flex", alignItems: "center", gap: 8 }}>`, add the Create-task button immediately **before** the existing Refresh `<Button …aria-label="Refresh analysis" />`:

```tsx
        {onCreateTask && (
          <Button
            size="small"
            appearance="subtle"
            icon={<Add16Regular />}
            onClick={onCreateTask}
            aria-label="Create task"
          />
        )}
```

- [ ] **Step 4: Run tests to verify they pass**

Run: `npx vitest run tests/components/EmailInsightBanner.test.tsx`
Expected: PASS — the three new cases plus the existing eight.

- [ ] **Step 5: Gates + commit**

```bash
npx prettier --write src/taskpane/components/EmailInsightBanner.tsx tests/components/EmailInsightBanner.test.tsx
npm run test && npx tsc --noEmit && npm run lint
git add src/taskpane/components/EmailInsightBanner.tsx tests/components/EmailInsightBanner.test.tsx
git commit -m "feat(tasks): add Create task button to EmailInsightBanner"
```

---

## Task 4: `ChatPanel` wiring — header entry, panel-swap, handlers

**Files:**
- Modify: `src/taskpane/components/ChatPanel.tsx` — imports, `showTasks` + `tasks` state, `handleCreateTask*` handlers, header button, panel-swap `if (showTasks)`, banner `onCreateTask` prop.
- Test: `tests/components/ChatPanel.test.tsx`

**Interfaces:**
- Consumes: `TasksPanel` from `./TasksPanel`; `loadTasks`, `createTask`, `toggleTaskDone`, `updateTaskTitle`, `updateTaskDueDate`, `deleteTask`, `type FollowUpTask` from `../tasks`; `TaskListSquareLtr24Regular` from `@fluentui/react-icons`; existing `emailContext`, `emailInsight`.

- [ ] **Step 1: Write the failing tests**

Add to `tests/components/ChatPanel.test.tsx`. First extend the settings mock so auto-analyze can surface the banner, then add the cases. Add this mock near the other `vi.mock` calls (the `../../src/taskpane/tasks` module is real — it uses jsdom `localStorage`, cleared per test):

```typescript
// (no mock for tasks.ts — exercise the real localStorage-backed store)
```

Add these tests inside the top-level `describe('ChatPanel', …)` (they define their own `onSettings` locally to avoid the nested-scope pitfall):

```typescript
  it("ChatPanel_TasksButton_OpensTasksPanel", async () => {
    localStorage.clear();
    wrap(<ChatPanel onSettings={vi.fn()} />);
    fireEvent.click(await screen.findByRole("button", { name: /^tasks$/i }));
    expect(screen.getByText(/no tasks yet/i)).not.toBeNull();
  });

  it("ChatPanel_CreateTaskFromBanner_PersistsTask", async () => {
    localStorage.clear();
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: "https://api.openai.com/v1",
      apiKey: "sk-test",
      model: "gpt-4o-mini",
      graphClientId: "",
      autoAnalyze: true,
    });
    vi.mocked(getEmailContext).mockResolvedValue({ subject: "Invoice", from: "billing@x.com", body: "Pay." });
    vi.mocked(classifyEmail).mockResolvedValue({ urgency: "high", actions: ["reply"], asks: [], intent: "Wants payment" });
    wrap(<ChatPanel onSettings={vi.fn()} />);
    // Wait for the banner (insight intent) to appear, then create a task from it.
    fireEvent.click(await screen.findByRole("button", { name: /create task/i }));
    // Open the Tasks panel and confirm the task persisted (title defaults to the intent).
    fireEvent.click(await screen.findByRole("button", { name: /^tasks$/i }));
    expect(await screen.findByDisplayValue("Wants payment")).not.toBeNull();
  });
```

> `classifyEmail` is already imported and mocked in this file (from the Axis 3 tests). If the `vi.mock('../../src/taskpane/insights', …)` line is present, reuse it; it is.

- [ ] **Step 2: Run tests to verify they fail**

Run: `npx vitest run tests/components/ChatPanel.test.tsx -t "Task"`
Expected: FAIL — no Tasks button / banner create-task button not wired.

- [ ] **Step 3: Add imports**

In `src/taskpane/components/ChatPanel.tsx`, add after the `EmailInsightBanner` import (near line 32):

```typescript
import { TasksPanel } from "./TasksPanel";
import {
  loadTasks,
  createTask,
  toggleTaskDone,
  updateTaskTitle,
  updateTaskDueDate,
  deleteTask,
  type FollowUpTask,
} from "../tasks";
```

Add `TaskListSquareLtr24Regular` to the `@fluentui/react-icons` import block (alongside `Board24Regular`):

```typescript
  Board24Regular,
  TaskListSquareLtr24Regular,
```

- [ ] **Step 4: Add state + handlers**

After the `handleAnalyze` block (right after the `useEmailInsight` wiring added in Axis 3, ~line 138), add:

```typescript
  const [showTasks, setShowTasks] = useState(false);
  const [tasks, setTasks] = useState<FollowUpTask[]>([]);

  const openTasks = () => {
    setTasks(loadTasks());
    setShowTasks(true);
  };

  // Build a task from the open email. Title falls back to "Re: <subject>" when
  // there is no insight intent to seed it. No-op when no email is open.
  const handleCreateTaskFromEmail = (title: string) => {
    if (!emailContext) return;
    createTask({ title, email: { subject: emailContext.subject, from: emailContext.from } });
    setTasks(loadTasks());
  };

  const handleCreateTaskFromBanner = () => {
    if (!emailContext) return;
    const title = emailInsight?.intent?.trim() || `Re: ${emailContext.subject}`;
    createTask({ title, email: { subject: emailContext.subject, from: emailContext.from } });
    setTasks(loadTasks());
  };
```

- [ ] **Step 5: Add the panel-swap**

Immediately before the `if (showHistory) {` block (~line 490), add:

```tsx
  if (showTasks) {
    return (
      <TasksPanel
        tasks={tasks}
        canAddFromEmail={!!emailContext}
        defaultNewTitle={emailContext ? `Re: ${emailContext.subject}` : ""}
        onAdd={handleCreateTaskFromEmail}
        onToggleDone={(id) => setTasks(toggleTaskDone(id))}
        onUpdateTitle={(id, title) => setTasks(updateTaskTitle(id, title))}
        onUpdateDueDate={(id, dueDate) => setTasks(updateTaskDueDate(id, dueDate))}
        onDelete={(id) => setTasks(deleteTask(id))}
        onClose={() => setShowTasks(false)}
      />
    );
  }
```

- [ ] **Step 6: Add the header Tasks button**

In the header button group, immediately after the Dashboard `<Button … aria-label="Dashboard" onClick={() => void openDashboard()} />` (~line 604), add:

```tsx
          <Button
            appearance="subtle"
            size="small"
            icon={<TaskListSquareLtr24Regular />}
            aria-label="Tasks"
            onClick={openTasks}
          />
```

- [ ] **Step 7: Wire the banner's create-task callback**

In the `<EmailInsightBanner …/>` render (added in Axis 3), add the `onCreateTask` prop:

```tsx
      <EmailInsightBanner
        insight={emailInsight}
        state={insightState}
        autoAnalyze={insightSettings.autoAnalyze}
        onAnalyze={handleAnalyze}
        onRefresh={refreshInsight}
        onCreateTask={handleCreateTaskFromBanner}
      />
```

- [ ] **Step 8: Run tests to verify they pass**

Run: `npx vitest run tests/components/ChatPanel.test.tsx`
Expected: PASS — existing suite plus the two new cases.

- [ ] **Step 9: Gates + commit**

```bash
npx prettier --write src/taskpane/components/ChatPanel.tsx tests/components/ChatPanel.test.tsx
npm run test && npx tsc --noEmit && npm run lint
git add src/taskpane/components/ChatPanel.tsx tests/components/ChatPanel.test.tsx
git commit -m "feat(tasks): wire TasksPanel + banner create-task into ChatPanel"
```

---

## Self-Review (completed during planning)

**Spec coverage:** Local store (`tasks.ts`) → Task 1. TasksPanel (list, add-from-email, overdue, toggle/edit/delete, empty state) → Task 2. Banner one-click create → Task 3. Header entry + panel-swap + handlers + banner wiring → Task 4. Error handling (swallowed read/write, no PII logged) → Task 1's `readAll`/`writeAll` (parity with `history.ts`). Testing coverage bar → Task 1 Step 5. All spec sections covered.

**Placeholder scan:** No TBD/TODO. Full code shown for every create step and every ChatPanel edit. The ChatPanel test's settings/insights mocks are described as "reuse existing" because they already exist in that file from Axis 3 — concrete, not placeholder.

**Type consistency:** `FollowUpTask`/`TaskEmailSnapshot`/`TASKS_KEY` defined in Task 1, consumed unchanged in Tasks 2 & 4. `TasksPanelProps` (Task 2) matches the render in Task 4 exactly (`canAddFromEmail`, `defaultNewTitle`, `onAdd`, `onToggleDone`, `onUpdateTitle`, `onUpdateDueDate`, `onDelete`, `onClose`). `isOverdue(task, now?)` defined in Task 1, called with one arg in the panel (Task 2). `onCreateTask?` added in Task 3, supplied in Task 4. Handler `createTask({ title, email })` signature matches Task 1. `emailInsight`/`emailContext` are the identifiers introduced by the Axis 3 hook wiring already in ChatPanel.

**Dependency note:** This plan builds on the Axis 3 work (the `EmailInsightBanner`, the `useEmailInsight` wiring in ChatPanel, and the `insights`/settings mocks in `ChatPanel.test.tsx`). Those are already committed on this branch, so Task 3 and Task 4 edit existing, present code.
```
