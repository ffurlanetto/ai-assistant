# Plan — Gap #2: coaching (tone/length) with memory, stateless agent

> Goal: writing coaching (tone, length, clarity) that **improves across multiple iterations**,
> without a backend and with a **stateless agent**.

## The problem: memory without state

`agent-loop` is stateless: `runAgentLoop` rebuilds `messages` on every send. Two levels of
memory are missing:
1. **Session memory** (iterations on the same draft) — partially there already: `ChatPanel`
   keeps `messages` during the session, but everything is lost when the panel reloads.
2. **Long-term memory** (the user's writing style, tone preferences) — nonexistent.

## Approach: externalize state, lightweight RAG

The agent **stays stateless**. We externalize the memory and **re-inject it into the system prompt**
on each request (retrieval-augmented):

- **Persistent style profile** — a compact `StyleProfile` object (preferred tone, default length,
  greeting/signature, do's/don'ts, language) stored in `roamingSettings`.
  **32 KB constraint** → we don't store raw history but a **distilled summary** (≤ ~2 KB),
  updated by the LLM ("distill the style preferences from this exchange").
- **In-session coaching** — on a draft, the user iterates ("shorter", "more formal");
  the session history serves as context. At the end, a "remember this style" option → updates
  the persistent `StyleProfile`.
- **Injection**: `buildSystemPrompt` adds a `[STYLE PROFILE]` block when the profile exists.

This way the memory lives **outside** the agent; the agent receives it as input. No backend required.

## Decisions to confirm

- **Profile scope**: global per user (recommended, simple) vs per recipient/context
  (richer, more storage). v1 = global.
- **Update**: explicit ("remember this style" button) recommended — avoids silent drift
  and the cost of an LLM call on every exchange. (Alternative: auto-distillation at end of session.)

## Files

- `src/taskpane/style-memory.ts` — **new**: `StyleProfile` type, `loadStyleProfile()`,
  `saveStyleProfile()` (roamingSettings), `distillStyleProfile(history, settings)` (LLM call → summary).
- `src/taskpane/agent-loop.ts` — `buildSystemPrompt` injects `[STYLE PROFILE]`; optional coaching
  tool `refine_draft(draft, instruction)` (tone/length).
- `src/taskpane/components/ChatPanel.tsx` — coaching controls (tone/length) + "remember this style" button.
- Associated tests.

---

### Task 1 — Persistent style profile

- [ ] `style-memory.ts`: type `StyleProfile { tone; length; greeting; signature; dosAndDonts; language }`,
  `loadStyleProfile(): StyleProfile | null` and `saveStyleProfile(p)` via `roamingSettings` (key `styleProfile`, JSON).
- [ ] Tests: save→load round-trip; absence → `null`. Mock roamingSettings.
- [ ] `buildSystemPrompt(adapter, emailContext, styleProfile?)`: add a `[STYLE PROFILE]…[/STYLE PROFILE]` block when present. Test: profile present → block in the prompt; absent → no block.
- [ ] Commit `feat: persistent style profile injected into system prompt`.

### Task 2 — Style distillation (LLM) + remember button

- [ ] `distillStyleProfile(history: Message[], settings): Promise<StyleProfile>`: `sendChat` call with an instruction "extract a compact style profile (JSON)". Bound the size (≤ 2 KB). Robust parser (invalid JSON → clear error, see B6).
- [ ] Tests: mocked LLM response → parsed profile; invalid JSON → explicit error (no crash).
- [ ] `ChatPanel`: "Remember this style" button → `distillStyleProfile(messages)` → `saveStyleProfile`. Feedback (Spinner/toast).
- [ ] Component test: click → `saveStyleProfile` called with the distilled profile.
- [ ] Commit `feat: distill and save writing-style profile from a session`.

### Task 3 — In-session coaching controls (tone / length)

- [ ] `ChatPanel`: controls (Fluent `Dropdown` tone: neutral/formal/friendly; length: short/medium/detailed) that, on a draft, send a refinement instruction (`refine_draft` or prompt) reusing the session history.
- [ ] Test: selecting "more formal" → new agent call with the instruction; the draft updates.
- [ ] Commit `feat: in-session tone/length coaching controls`.

## Out of scope (YAGNI)

Multiple profiles per recipient, continuous learning without confirmation, server/vector DB
storage (the distilled summary is enough under the 32 KB limit).

## Order

Task 1 → Task 2 → Task 3.
