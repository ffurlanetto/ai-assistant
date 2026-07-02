# Plan — Model selection via the OpenAI API `/models` endpoint

> Goal: instead of typing the model name by hand, **list** the models available via
> `GET {baseUrl}/models` (standard OpenAI endpoint, supported by Ollama and most compatible
> gateways) and **choose** from a dropdown.

## Approach

- `ai-client` gains `listModels(settings): Promise<string[]>` → `GET ${baseUrl}/models`,
  `Authorization: Bearer` if a key is present, parse `data[].id`, sort.
- `SettingsPanel` replaces the model text `Input` with an editable **`Combobox`** (Fluent v9) populated by
  `listModels`, with:
  - a refresh/reload button,
  - **free-text fallback** if the endpoint doesn't support `/models` or fails (some gateways),
  - keeping the current value even if it's absent from the list.

## Decisions

- **Editable Combobox** (not a strict Dropdown) → keeps free-text entry as fallback. Robustness first.
- **Lazy loading**: `/models` is only called when Settings opens (or on refresh click),
  not at app startup (avoids an unnecessary network call at boot).
- **Errors**: a `/models` failure is not blocking → discreet message + free-text entry.

## Files

- `src/taskpane/ai-client.ts` — `listModels(settings): Promise<string[]>`.
- `src/taskpane/components/SettingsPanel.tsx` — model field as `Combobox` + refresh + fallback.
- Associated tests.

---

### Task 1 — `listModels` in `ai-client`

- [ ] `listModels(settings)`: `fetch(`${baseUrl}/models`, { headers })`. If `!ok` → `throw new AiError(...)`. Parse `data: {id}[]` → sorted `string[]`. Reuse the existing key/loopback exemption for headers.
- [ ] Tests: mocked response `{data:[{id:'gpt-oss-120b'},{id:'llama3'}]}` → `['gpt-oss-120b','llama3']`; `!ok` → `AiError`; endpoint without `/models` (404) → `AiError` (fallback handled by the UI).
- [ ] Commit `feat: list models via OpenAI /models endpoint`.

### Task 2 — Model picker in SettingsPanel

- [ ] Replace the "Model" `Input` with an editable Fluent v9 `Combobox`. State `models: string[]`, `loadingModels`, `modelsError`.
- [ ] On panel mount (or "Refresh" click): `listModels(settings)` → populate; on error → `modelsError` (discreet message) + keep free-text entry.
- [ ] The current value `settings.model` stays selectable/editable even if absent from the list; `handleSave` unchanged.
- [ ] Honor gap #5's policy: if `model` is `locked`/`hidden`, disable/hide it (no unnecessary fetch).
- [ ] Component tests: mocked list → options present; selection updates `settings.model`; error → free-text fallback works.
- [ ] Commit `feat: model picker (Combobox) populated from /models`.

## Out of scope (YAGNI)

Model metadata (context, price), capability filtering, persistent list cache.

## Order

Task 1 → Task 2.
