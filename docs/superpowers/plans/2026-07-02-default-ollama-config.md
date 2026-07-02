# Plan — Configuration defaults (Ollama endpoint, blank key, gpt-oss-120b model)

> Goal: provide ready-to-use default values for a **local Ollama** setup — base URL,
> API key, and model — via build-time constants in `config.ts`, **like `GRAPH_CLIENT_ID`**.
> Defaults: `baseUrl = http://localhost:11434/v1` (Ollama's OpenAI-compatible endpoint),
> `apiKey = ""` (local Ollama requires no key), `model = gpt-oss-120b`.
>
> Nature: code. `npm run test` + `npx tsc --noEmit` + `npm run lint` green before each commit.

## Current state

- `src/taskpane/config.ts`: already contains `GRAPH_CLIENT_ID` (build-time constant overridable via settings).
- `src/taskpane/settings.ts`: `DEFAULTS` object hardcoded to OpenAI
  (`https://api.openai.com/v1`, `""`, `gpt-4o-mini`); `loadSettings` returns these defaults when
  `roamingSettings` is empty.
- `src/taskpane/ai-client.ts`: doesn't require a key when the base URL is loopback
  (`isLoopbackBaseUrl`, module-private) — so Ollama works without a key.
- `src/taskpane/components/ChatPanel.tsx:59`: **unconditionally blocks** if `!settings.apiKey`
  (`onSettings(); return;`) — incompatible with a blank-key default + Ollama.
- `tests/settings.test.ts`: asserts the current OpenAI defaults.

---

### Task 1 — Default constants in `config.ts` and wiring in `settings.ts`

**Files:**
- Modify: `src/taskpane/config.ts`
- Modify: `src/taskpane/settings.ts`
- Test: `tests/settings.test.ts`

**Interfaces:**
- Produces: `DEFAULT_BASE_URL: string`, `DEFAULT_API_KEY: string`, `DEFAULT_MODEL: string` (`./config`).

- [ ] **Step 1: Update the default-value tests (expected failure)**

In `tests/settings.test.ts`, in the test that loads the defaults (empty roamingSettings), replace
the expected values:
- `expect(settings.baseUrl).toBe('https://api.openai.com/v1')` → `toBe('http://localhost:11434/v1')`
- `expect(settings.model).toBe('gpt-4o-mini')` → `toBe('gpt-oss-120b')`
- Check/keep `expect(settings.apiKey).toBe('')` (blank-key default; add it if missing).

- [ ] **Step 2: Run, verify failure**

Run: `npm run test -- tests/settings.test.ts`
Expected: FAIL — the defaults still return OpenAI.

- [ ] **Step 3: Add the constants in `config.ts`**

Add, with a doc-comment consistent with `GRAPH_CLIENT_ID`:

```typescript
// Default AI provider configuration (build-time, overridable per-user via
// Settings). Mirrors GRAPH_CLIENT_ID: paste deploy-wide defaults here so users
// get a working setup with no manual configuration.
//
// Defaults target a local Ollama server exposing the OpenAI-compatible API.
// Ollama needs no API key, and http is fine because localhost is a secure
// context (see isValidBaseUrl / isLoopbackHost in settings.ts).
export const DEFAULT_BASE_URL = "http://localhost:11434/v1";
export const DEFAULT_API_KEY = "";
export const DEFAULT_MODEL = "gpt-oss-120b";
```

- [ ] **Step 4: Wire the constants into `settings.ts`**

At the top of `settings.ts`:

```typescript
import { DEFAULT_BASE_URL, DEFAULT_API_KEY, DEFAULT_MODEL } from "./config";
```

Replace the `DEFAULTS` object with:

```typescript
const DEFAULTS: AddinSettings = {
  baseUrl: DEFAULT_BASE_URL,
  apiKey: DEFAULT_API_KEY,
  model: DEFAULT_MODEL,
  graphClientId: "",
};
```

- [ ] **Step 5: Run tests + tsc + lint**

Run: `npm run test -- tests/settings.test.ts && npx tsc --noEmit && npm run lint`
Expected: tests green, zero type errors, zero warnings.

- [ ] **Step 6: Commit**

```bash
git add src/taskpane/config.ts src/taskpane/settings.ts tests/settings.test.ts
git commit -m "feat: default AI config to local Ollama (gpt-oss-120b, no key)

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

### Task 2 — Allow a blank key when the base URL is loopback (Ollama)

Without this, the blank-key default sends the user back to settings instead of letting them chat.

**Files:**
- Modify: `src/taskpane/settings.ts` (expose `isLoopbackBaseUrl`)
- Modify: `src/taskpane/ai-client.ts` (reuse the helper — DRY)
- Modify: `src/taskpane/components/ChatPanel.tsx` (key gate)
- Test: `tests/components/ChatPanel.test.tsx`

**Interfaces:**
- Produces: `isLoopbackBaseUrl(url: string): boolean` (`./settings`).
- Consumes: this helper in `ai-client.ts` and `ChatPanel.tsx`.

- [ ] **Step 1: Write the failing test** (`tests/components/ChatPanel.test.tsx`)

Add a test: blank key **but** loopback base URL → does **not** call `onSettings`, does
send the message.

```typescript
  it('ChatPanel_WhenApiKeyBlankButLoopbackBaseUrl_SendsWithoutOpeningSettings', async () => {
    vi.mocked(loadSettings).mockReturnValue({
      baseUrl: 'http://localhost:11434/v1',
      apiKey: '',
      model: 'gpt-oss-120b',
      graphClientId: '',
    });
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => screen.queryByRole('textbox') !== null);

    fireEvent.change(screen.getByRole('textbox'), { target: { value: 'Hello' } });
    fireEvent.click(screen.getByRole('button', { name: /send/i }));

    await waitFor(() => expect(screen.queryByText('Here is your answer.')).not.toBeNull());
    expect(onSettings).not.toHaveBeenCalled();
  });
```

(The existing test `ChatPanel_WhenApiKeyMissing_CallsOnSettings` uses `baseUrl: ''` — not
loopback — and should keep redirecting: leave it unchanged.)

- [ ] **Step 2: Run, verify failure**

Run: `npm run test -- tests/components/ChatPanel.test.tsx -t "Loopback"`
Expected: FAIL — the current gate calls `onSettings` as soon as the key is blank.

- [ ] **Step 3: Expose `isLoopbackBaseUrl` in `settings.ts`**

Add after `isLoopbackHost`:

```typescript
/** True when a base URL points at a loopback host (secure context, key optional). */
export function isLoopbackBaseUrl(url: string): boolean {
  try {
    return isLoopbackHost(new URL(url).hostname);
  } catch {
    return false;
  }
}
```

- [ ] **Step 4: Reuse the helper in `ai-client.ts` (DRY)**

Remove the local `isLoopbackBaseUrl` function from `ai-client.ts` and import it from `./settings`:

```typescript
import { isLoopbackBaseUrl, type AddinSettings } from "./settings";
```

(The existing condition `if (!settings.apiKey && !isLoopbackBaseUrl(settings.baseUrl))` stays identical.)

- [ ] **Step 5: Relax the gate in `ChatPanel.tsx`**

Import the helper and modify the guard (line ~59):

```typescript
import { loadSettings, isLoopbackBaseUrl } from "../settings";
```

```typescript
    if (!settings.apiKey && !isLoopbackBaseUrl(settings.baseUrl)) {
      onSettings();
      return;
    }
```

- [ ] **Step 6: Full suite + tsc + lint**

Run: `npm run test && npx tsc --noEmit && npm run lint`
Expected: all green (new loopback test OK; `ChatPanel_WhenApiKeyMissing_CallsOnSettings` and
the `ai-client` loopback tests unchanged and green).

- [ ] **Step 7: Commit**

```bash
git add src/taskpane/settings.ts src/taskpane/ai-client.ts src/taskpane/components/ChatPanel.tsx tests/components/ChatPanel.test.tsx
git commit -m "feat: allow blank API key when base URL is loopback (Ollama)

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

## Points of attention

- **Base URL validation**: `isValidBaseUrl` already allows `http://` on loopback → the Ollama default
  `http://localhost:11434/v1` passes `SettingsPanel` validation with no change.
- **User override**: the defaults remain overridable via `SettingsPanel` (Base URL / API
  Key / Model) and persisted in `roamingSettings` — mechanism unchanged.
- **Consistency with `GRAPH_CLIENT_ID`**: all deployable values now live in
  `config.ts`. A deployer pointing at OpenAI/another provider edits these constants (or the user
  overrides via settings).
- **YAGNI**: no provider picker or Ollama auto-detection; just a default + override.

## Order

Task 1 (config defaults) → Task 2 (loopback key gate).
