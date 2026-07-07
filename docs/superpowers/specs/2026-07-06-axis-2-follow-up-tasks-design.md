# Axis 2 (v1) — Follow-up Tasks — Design Spec

**Date:** 2026-07-06
**Status:** Approved (design)
**Roadmap:** Bloc B, Axis 2 — Action tracking (`docs/superpowers/plans/2026-07-05-bloc-b-copilot-roadmap.md`). Axis 2 bundles tasks, reminders, and snooze; **this spec covers the follow-up-tasks slice only.** Reminders and snooze are separate future slices.

## Goal

Let the user turn the currently-open email into a persisted follow-up task (editable title, optional due date, email snapshot, done/undone), managed in a dedicated Tasks panel and creatable in one click from the Email Insight banner. Tasks survive across sessions via local storage — no Microsoft To Do / Graph sync in v1.

## Scope decisions (locked during brainstorming)

1. **V1 capability:** follow-up **tasks** only (not reminders, not snooze).
2. **Backend:** **local store** — `localStorage`, reusing the `history.ts` pattern. No new Graph scope, no manifest change, no extra consent; works on the EWS fallback and offline. Tasks are *not* written to Microsoft To Do (a later Graph-backed slice may add sync).
3. **Entry points & surface:** a header **Tasks** panel (peer of History/Dashboard) **plus** a single one-click "Create task" affordance on the `EmailInsightBanner`.
4. **Task model:** lean — `title`, optional `dueDate`, email snapshot, `done`; create / toggle-done / delete / edit-title; overdue badge. No notes, no reopen-original-email.

## Deliberate simplifications (flagged & accepted)

- **Single "Create task" button on the banner**, not one button per suggested action. Keeps `EmailInsightBanner` within the CLAUDE.md "small, single-purpose" maintainability bar. Per-action task buttons are a possible later slice.
- **Snapshot is subject + sender only.** `EmailContext` (`office-mail.ts`) exposes `{ subject, body, from }` and carries **no received date**, so the task stores subject+from; `createdAt` (task creation time) serves as the "captured on" timestamp.
- **No reopen-the-original-email.** Reliably navigating to a specific stored message needs a Graph deep-link / message id, which the local + EWS path lacks. Deferred to a later Graph slice.

## Architecture & modules

Mirrors the existing `history.ts` boundary + panel-swap pattern.

- **`src/taskpane/tasks.ts`** (create) — pure boundary module. No Office.js, no React. Owns the versioned `localStorage` key and all task CRUD. Same load-modify-save shape as `history.ts` (`loadHistory`/`saveHistory`/`deleteConversation`).
- **`src/taskpane/components/TasksPanel.tsx`** (create) — presentational panel. Receives `tasks` + callbacks; renders the list and the "add from this email" form. Performs **no** storage calls itself.
- **`src/taskpane/components/EmailInsightBanner.tsx`** (modify) — gains one optional `onCreateTask?: () => void` prop and a small "Create task" icon button (next to Refresh), rendered only when an insight is present.
- **`src/taskpane/components/ChatPanel.tsx`** (modify) — a `showTasks` panel-swap, a header **Tasks** entry button (alongside History/Dashboard), and the handlers that call `tasks.ts` and pass callbacks down.

## Data model

```ts
export interface TaskEmailSnapshot {
  subject: string;
  from: string;
}

export interface FollowUpTask {
  id: string;                 // newTaskId()
  title: string;              // editable
  dueDate?: string;           // ISO date, e.g. "2026-07-10"; optional
  email: TaskEmailSnapshot;   // captured at creation
  done: boolean;
  createdAt: number;          // ms epoch — also the "captured on" date
}
```

- **Overdue** = `dueDate` is set AND `!done` AND `dueDate` is strictly before today (date-only comparison).
- Storage key: `aiAssistant.tasks.v1` (versioned, matching `history.ts`'s `aiAssistant.history.v1`).

### `tasks.ts` API

Signatures mirror `history.ts`. Mutators load → modify → persist → return the updated list.

- `loadTasks(): FollowUpTask[]`
- `createTask(input: { title: string; dueDate?: string; email: TaskEmailSnapshot }): FollowUpTask` — generates `id` + `createdAt`, sets `done: false`, persists, returns the created task.
- `toggleTaskDone(id: string): FollowUpTask[]`
- `updateTaskTitle(id: string, title: string): FollowUpTask[]`
- `updateTaskDueDate(id: string, dueDate: string | undefined): FollowUpTask[]`
- `deleteTask(id: string): FollowUpTask[]`
- `isOverdue(task: FollowUpTask, now?: Date): boolean`
- `newTaskId(): string`

## UI / data flow

- The header gets a **Tasks** button; clicking it sets `showTasks`, and `ChatPanel` early-returns `<TasksPanel …/>` (same mechanism as `showHistory` / `showDashboard`).
- `TasksPanel` loads via `loadTasks()` on open into local state, and re-loads after each mutation (identical to how the History panel refreshes).
- **List ordering:** open tasks first (overdue ones badged in red), then done tasks. Each row: a checkbox (toggle done), an inline-editable title, an optional due-date input, and a delete (✕) control.
- **Add from this email:** a small form prefilling `title = "Re: <subject>"` from `emailContext`; disabled when no email is open.
- **Banner path:** the banner's "Create task" button invokes `onCreateTask`; `ChatPanel` builds a task from `emailContext` (subject/from) with `title` defaulting to `insight.intent` (falling back to `Re: <subject>`), persists it via `createTask`, and shows a subtle confirmation (`MessageBar` / transient feedback).

## Error handling

- `loadTasks()` swallows read/parse errors and returns `[]` — exactly like `loadHistory`.
- A `localStorage` quota/write failure on save is caught, surfaced as a Fluent `MessageBar` in the panel ("Couldn't save task."), and logged via `debugLog` **without task content** (subject/sender are PII). Never crashes.
- Empty state: a friendly "No tasks yet." message in the panel.

## Testing

Vitest + React Testing Library. Naming `[Subject]_[Scenario]_[ExpectedResult]`. All component renders wrapped in `<FluentProvider theme={…}>`.

- **`tests/tasks.test.ts`** — create / load / toggle-done / updateTitle / updateDueDate / delete; overdue true & false (incl. done-but-past → not overdue); corrupt-JSON → `[]`; id uniqueness. `src/taskpane/tasks.ts` added to `vitest.config.mts` coverage `include`; **≥ 80% branches**.
- **`tests/components/TasksPanel.test.tsx`** — renders open-before-done ordering; overdue badge; toggle / delete / edit-title fire their callbacks; add-from-email prefills title and is disabled without an email; empty state.
- **`tests/components/EmailInsightBanner.test.tsx`** (extend) — "Create task" button fires `onCreateTask` when an insight is present; button absent when there is no insight.
- **`tests/components/ChatPanel.test.tsx`** (extend) — the header Tasks button opens the panel; the banner's create-task path persists a task.

## Files touched

**Create:** `src/taskpane/tasks.ts`, `src/taskpane/components/TasksPanel.tsx`, `tests/tasks.test.ts`, `tests/components/TasksPanel.test.tsx`.
**Modify:** `src/taskpane/components/EmailInsightBanner.tsx`, `src/taskpane/components/ChatPanel.tsx`, `vitest.config.mts`, `tests/components/EmailInsightBanner.test.tsx`, `tests/components/ChatPanel.test.tsx`.

## Out of scope (future slices)

- Microsoft To Do / Planner (Graph `Tasks.ReadWrite`) sync.
- Reminders and snooze (the other two Axis 2 capabilities).
- Reopening the original email from a task.
- Per-suggested-action "create task" buttons.
- Notes field and a full edit form.
