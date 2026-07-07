# Plan — Gap #3: streaming, citations, image & table rendering

> Goal: streaming responses, citations of source emails, and rich rendering (Markdown: tables,
> images, code) in the chat — with anti-XSS sanitization.

## Approach

Three independent workstreams:
1. **Streaming** — `ai-client` exposes an SSE variant (`stream: true`); `agent-loop` streams the
   **final response text** (tool turns remain unstreamed). `ChatPanel` displays the increment.
2. **Citations** — deterministic: **track the emails read** (`get_email_body`) during a turn and
   display a "Sources" list (subject + sender) under the response. No reliance on the model's
   goodwill.
3. **Rich rendering** — replace `ChatMessage`'s plain-text rendering with **Markdown** (`react-markdown`
   + `remark-gfm` for tables) with **sanitization** (`rehype-sanitize`), images allowed via an
   allowlist of schemes (`https:`, `data:` image).

## Decisions

- **Streaming + tools**: v1 only streams the final response (after tool resolution). The
  current tool status (`onToolStatus`) stays.
- **Rendering security**: strict allowlist (`rehype-sanitize`), no arbitrary raw HTML, `target=_blank`
  + `rel=noopener` on links. (Extends A5 / XSS.)
- **Dependencies**: `react-markdown`, `remark-gfm`, `rehype-sanitize` — pinned versions.

## Files

- `src/taskpane/ai-client.ts` — `sendChatStream(messages, tools, settings, onDelta)`.
- `src/taskpane/agent-loop.ts` — `runAgentLoop` accepts an `onDelta` for the final turn; also returns `sources` (emails read).
- `src/taskpane/components/ChatMessage.tsx` — sanitized Markdown rendering.
- `src/taskpane/components/ChatPanel.tsx` — incremental display + "Sources" block.
- `src/taskpane/components/Citations.tsx` — **new**: list of sources.
- Associated tests.

---

### Task 1 — Streaming in `ai-client`

- [ ] `sendChatStream(...)`: `fetch` with `body: { ..., stream: true }`, read `response.body` (ReadableStream), parse `data: {json}` lines (accumulate `choices[0].delta.content`), stop on `data: [DONE]`. Handle `tool_calls` in delta form (accumulate) — if tool_calls appear, don't stream, return as today.
- [ ] Tests: mock an SSE `ReadableStream` → `onDelta` called in chunks, correct concatenated result; stream with tool_calls → unstreamed behavior.
- [ ] Commit `feat: SSE streaming in ai-client`.

### Task 2 — Wire streaming into the agent-loop and UI

- [ ] `runAgentLoop(..., onDelta?)`: on the **last** turn (no tool_calls expected), use `sendChatStream` with `onDelta`; otherwise keep `sendChat`.
- [ ] `ChatPanel`: display the increment live (update the last assistant message on each delta). Replace the "typing" indicator with text being written.
- [ ] Component test: mocked deltas → text appears progressively then settles.
- [ ] Commit `feat: stream assistant replies in ChatPanel`.

### Task 3 — Deterministic citations

- [ ] `agent-loop`: during execution, collect `{id, subject, from}` for emails passed to `get_email_body` (and results from `search_emails`/`list_emails` actually read). `runAgentLoop` returns `{ text, sources }`.
- [ ] `Citations.tsx`: renders a compact "Sources: [subject — sender]" list. Empty → nothing.
- [ ] `ChatPanel`: store `sources` per assistant message and display them under the response.
- [ ] Tests: a turn that reads 2 emails → 2 sources rendered; turn without reading → no block.
- [ ] Commit `feat: cite source emails under answers`.

### Task 4 — Sanitized Markdown rendering (tables, images, code)

- [ ] Add `react-markdown`, `remark-gfm`, `rehype-sanitize` (pinned versions).
- [ ] `ChatMessage`: render `content` via `<ReactMarkdown remarkPlugins={[remarkGfm]} rehypePlugins={[[rehypeSanitize, schema]]}>`. Schema: allow tables, images (`src` `https:`/`data:image`), links (`https:`), code. Forbid any dangerous raw HTML.
- [ ] Fluent-consistent styling (tokens) for tables/code.
- [ ] Tests: rendering a GFM table → `<table>`; `https` image → `<img>`; `<script>`/`javascript:` attempt → stripped (assert not rendered).
- [ ] Commit `feat: sanitized Markdown rendering (tables, images, code) in chat`.

## Out of scope (YAGNI)

Streaming during tool turns, inline attachment rendering, LaTeX/mermaid, clickable citations
opening the email (improvable later).

## Order

Task 1 → Task 2 (streaming); Task 3 (citations) and Task 4 (Markdown) are independent.
