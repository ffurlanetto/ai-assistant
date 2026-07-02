# Graph/NAA Auth Flow Rework Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Réparer le flux d'auth Graph/NAA — jamais de popup au montage, EWS joignable en on-premises, et une action « Connecter le compte » depuis un geste utilisateur.

**Architecture:** `office-auth.ts` sépare l'acquisition de token en silencieuse vs interactive et expose `isNaaSupported()`. `detectAdapter` (au montage) est gaté sur le support NAA et n'utilise que le chemin silencieux ; `connectGraphAdapter` fait l'acquisition interactive depuis un clic. `ChatPanel` affiche une MessageBar « Connecter le compte » quand l'adaptateur est `unavailable`.

**Tech Stack:** TypeScript · React 18 · Fluent UI v9 (`@fluentui/react-components`) · `@azure/msal-browser` (NAA) · Office.js · Vitest + React Testing Library.

## Global Constraints

- Tout appel Office.js / MSAL reste dans `office-auth.ts` / `mailbox-adapter.ts` (frontière) ; aucun composant n'importe Office ou MSAL directement.
- Jamais de popup interactive hors d'un geste utilisateur.
- Ne jamais loguer tokens ni PII ; erreurs d'auth loguées via `debugLog` avec le **nom** d'erreur seulement, jamais le message.
- Fluent UI v9 uniquement.
- `clientId` résolu partout par `settings.graphClientId || GRAPH_CLIENT_ID`.
- Requirement set NAA vérifié via `Office.context.requirements.isSetSupported("NestedAppAuth", "1.1")`.
- Nommage des tests : `[Subject]_[Scenario]_[ExpectedResult]`.
- `npm run test`, `npx tsc --noEmit`, `npm run lint` verts avant tout commit.

## Fichiers touchés

- `src/taskpane/office-auth.ts` — remplace `getGraphToken` par `getGraphTokenSilent` + `getGraphTokenInteractive` ; ajoute `isNaaSupported`.
- `src/taskpane/mailbox-adapter.ts` — `detectAdapter` gaté NAA ; ajoute `connectGraphAdapter` ; reformule `CONNECT_ACCOUNT_MESSAGE` ; met à jour l'import.
- `src/taskpane/components/ChatPanel.tsx` — bouton « Connecter le compte » inline.
- `tests/vitest.setup.ts` — mock `Office.context.requirements.isSetSupported`.
- `tests/office-auth.test.ts` — réécrit pour la nouvelle API.
- `tests/mailbox-adapter.test.ts` — met à jour les tests `detectAdapter` + ajoute `connectGraphAdapter`.
- `tests/mailbox-adapter.real-config.test.ts` — **nouveau**, test-garde #8 avec config réelle.
- `tests/components/ChatPanel.test.tsx` — tests du bouton Connecter.

---

### Task 1: Cœur du flux d'auth (office-auth + detectAdapter)

**Files:**
- Modify: `src/taskpane/office-auth.ts`
- Modify: `src/taskpane/mailbox-adapter.ts:2` (import) et le bloc `detectAdapter`
- Modify: `tests/vitest.setup.ts`
- Modify: `tests/office-auth.test.ts`
- Modify: `tests/mailbox-adapter.test.ts`
- Create: `tests/mailbox-adapter.real-config.test.ts`

**Interfaces:**
- Consumes: `createNestablePublicClientApplication` (`@azure/msal-browser`), `Office.context.requirements.isSetSupported`, `GRAPH_CLIENT_ID` (`./config`), `AddinSettings` (`./settings`).
- Produces:
  - `getGraphTokenSilent(clientId: string): Promise<string | null>`
  - `getGraphTokenInteractive(clientId: string): Promise<string | null>`
  - `isNaaSupported(): boolean`
  - `detectAdapter(settings: AddinSettings): Promise<MailboxAdapter>` (comportement révisé)
  - `connectGraphAdapter(settings: AddinSettings): Promise<MailboxAdapter>`

- [ ] **Step 1: Ajouter le mock `requirements` au setup Office**

Dans `tests/vitest.setup.ts`, ajouter dans l'objet `context` (au même niveau que `mailbox` et `roamingSettings`) :

```typescript
    requirements: {
      isSetSupported: vi.fn(() => true),
    },
```

- [ ] **Step 2: Réécrire `tests/office-auth.test.ts` (tests qui échouent)**

Remplacer **tout** le contenu de `tests/office-auth.test.ts` par :

```typescript
import { describe, it, expect, vi, beforeEach } from 'vitest';
import { createNestablePublicClientApplication } from '@azure/msal-browser';
import {
  getGraphTokenSilent,
  getGraphTokenInteractive,
  isNaaSupported,
  __resetMsalForTests,
} from '../src/taskpane/office-auth';

vi.mock('@azure/msal-browser', () => ({
  createNestablePublicClientApplication: vi.fn(),
}));

function mockPca(overrides: Partial<{ silent: unknown; popup: unknown }>) {
  const acquireTokenSilent = vi.fn();
  const acquireTokenPopup = vi.fn();
  if (overrides.silent instanceof Error) acquireTokenSilent.mockRejectedValue(overrides.silent);
  else acquireTokenSilent.mockResolvedValue(overrides.silent);
  if (overrides.popup instanceof Error) acquireTokenPopup.mockRejectedValue(overrides.popup);
  else acquireTokenPopup.mockResolvedValue(overrides.popup);
  vi.mocked(createNestablePublicClientApplication).mockResolvedValue({
    acquireTokenSilent,
    acquireTokenPopup,
  } as never);
  return { acquireTokenSilent, acquireTokenPopup };
}

describe('office-auth token acquisition', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    __resetMsalForTests();
  });

  it('GetGraphTokenSilent_WhenAcquireSucceeds_ReturnsToken', async () => {
    const { acquireTokenPopup } = mockPca({ silent: { accessToken: 'silent-token' } });
    const token = await getGraphTokenSilent('client-123');
    expect(token).toBe('silent-token');
    expect(acquireTokenPopup).not.toHaveBeenCalled();
  });

  it('GetGraphTokenSilent_WhenAcquireFails_ReturnsNullWithoutPopup', async () => {
    const { acquireTokenPopup } = mockPca({ silent: new Error('no_account_error') });
    const token = await getGraphTokenSilent('client-123');
    expect(token).toBeNull();
    expect(acquireTokenPopup).not.toHaveBeenCalled();
  });

  it('GetGraphTokenSilent_WhenNoClientId_ReturnsNull', async () => {
    const token = await getGraphTokenSilent('');
    expect(token).toBeNull();
    expect(createNestablePublicClientApplication).not.toHaveBeenCalled();
  });

  it('GetGraphTokenInteractive_WhenPopupSucceeds_ReturnsToken', async () => {
    mockPca({ popup: { accessToken: 'popup-token' } });
    const token = await getGraphTokenInteractive('client-123');
    expect(token).toBe('popup-token');
  });

  it('GetGraphTokenInteractive_WhenPopupFails_ReturnsNull', async () => {
    mockPca({ popup: new Error('user cancelled') });
    const token = await getGraphTokenInteractive('client-123');
    expect(token).toBeNull();
  });

  it('IsNaaSupported_DelegatesToIsSetSupported', () => {
    vi.mocked(Office.context.requirements.isSetSupported).mockReturnValue(true);
    expect(isNaaSupported()).toBe(true);
    expect(Office.context.requirements.isSetSupported).toHaveBeenCalledWith('NestedAppAuth', '1.1');
  });
});
```

- [ ] **Step 3: Lancer, vérifier l'échec**

Run: `npm run test -- tests/office-auth.test.ts`
Expected: FAIL — `getGraphTokenSilent is not a function` (exports absents).

- [ ] **Step 4: Implémenter la nouvelle API dans `office-auth.ts`**

Dans `src/taskpane/office-auth.ts`, remplacer **toute** la fonction `getGraphToken` (le bloc `export async function getGraphToken(...) { ... }`) par les trois exports suivants ; laisser `GRAPH_SCOPES`, `AUTHORITY`, `getMsalInstance`, `__resetMsalForTests` inchangés :

```typescript
/**
 * Acquires a Graph token silently (no UI). Returns null on any failure — the
 * caller degrades gracefully; interactive sign-in happens only from a user
 * gesture via {@link getGraphTokenInteractive}.
 */
export async function getGraphTokenSilent(clientId: string): Promise<string | null> {
  if (!clientId) {
    return null;
  }
  try {
    const pca = await getMsalInstance(clientId);
    const result = await pca.acquireTokenSilent({ scopes: GRAPH_SCOPES });
    debugLog("auth:silent", "token acquired");
    return result.accessToken;
  } catch (error) {
    debugLog("auth:silent-failed", error instanceof Error ? error.name : "unknown");
    return null;
  }
}

/**
 * Acquires a Graph token via an interactive popup. MUST be called from a
 * synchronous user-gesture handler (e.g. a button click) or the browser blocks
 * the popup. Returns null on blocked/cancelled/declined.
 */
export async function getGraphTokenInteractive(clientId: string): Promise<string | null> {
  if (!clientId) {
    return null;
  }
  try {
    const pca = await getMsalInstance(clientId);
    const result = await pca.acquireTokenPopup({ scopes: GRAPH_SCOPES });
    debugLog("auth:popup", "token acquired");
    return result.accessToken;
  } catch (error) {
    debugLog("auth:popup-failed", error instanceof Error ? error.name : "unknown");
    return null;
  }
}

/** True when the host supports Nested App Authentication (Exchange Online). */
export function isNaaSupported(): boolean {
  return Office.context.requirements.isSetSupported("NestedAppAuth", "1.1");
}
```

Mettre à jour le doc-comment en tête de fichier si nécessaire (il ne doit plus mentionner `getGraphToken`).

- [ ] **Step 5: Lancer les tests office-auth, vérifier le succès**

Run: `npm run test -- tests/office-auth.test.ts`
Expected: PASS (6 tests).

- [ ] **Step 6: Mettre à jour `tests/mailbox-adapter.test.ts` (compile-break attendu)**

Dans `tests/mailbox-adapter.test.ts` :

6a. Remplacer le mock office-auth (lignes ~6-8) et l'import (ligne ~3) :

```typescript
import { getGraphTokenSilent, getGraphTokenInteractive, isNaaSupported } from '../src/taskpane/office-auth';
```

```typescript
vi.mock('../src/taskpane/office-auth', () => ({
  getGraphTokenSilent: vi.fn(),
  getGraphTokenInteractive: vi.fn(),
  isNaaSupported: vi.fn(() => true),
}));
```

6b. Remplacer **tout** le bloc `describe('detectAdapter', () => { ... })` par :

```typescript
describe('detectAdapter', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    configMock.GRAPH_CLIENT_ID = '';
    vi.mocked(isNaaSupported).mockReturnValue(true);
  });

  it('DetectAdapter_WhenNoClientId_ReturnsOfficeJsAdapter', async () => {
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: '' });
    expect(adapter.type).toBe('officejs');
    expect(getGraphTokenSilent).not.toHaveBeenCalled();
  });

  it('DetectAdapter_WhenNaaUnsupported_ReturnsOfficeJsAdapter', async () => {
    vi.mocked(isNaaSupported).mockReturnValue(false);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: 'client-123' });
    expect(adapter.type).toBe('officejs');
    expect(getGraphTokenSilent).not.toHaveBeenCalled();
  });

  it('DetectAdapter_WhenNaaSupportedAndSilentToken_ReturnsGraphAdapter', async () => {
    vi.mocked(getGraphTokenSilent).mockResolvedValue('graph-token-xyz');
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: 'client-123' });
    expect(adapter.type).toBe('graph');
    expect(getGraphTokenSilent).toHaveBeenCalledWith('client-123');
  });

  it('DetectAdapter_WhenNaaSupportedAndNoToken_ReturnsUnavailableAdapter', async () => {
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: 'client-123' });
    expect(adapter.type).toBe('unavailable');
  });

  it('DetectAdapter_WhenSettingsOverridePresent_TakesPrecedenceOverHardcoded', async () => {
    configMock.GRAPH_CLIENT_ID = 'hardcoded-app-id';
    vi.mocked(getGraphTokenSilent).mockResolvedValue('graph-token-xyz');
    await detectAdapter({ ...BASE_SETTINGS, graphClientId: 'override-id' });
    expect(getGraphTokenSilent).toHaveBeenCalledWith('override-id');
  });
});

describe('connectGraphAdapter', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    configMock.GRAPH_CLIENT_ID = '';
  });

  it('ConnectGraphAdapter_WhenInteractiveToken_ReturnsGraphAdapter', async () => {
    vi.mocked(getGraphTokenInteractive).mockResolvedValue('graph-token-xyz');
    const adapter = await connectGraphAdapter({ ...BASE_SETTINGS, graphClientId: 'client-123' });
    expect(adapter.type).toBe('graph');
    expect(getGraphTokenInteractive).toHaveBeenCalledWith('client-123');
  });

  it('ConnectGraphAdapter_WhenInteractiveFails_ReturnsUnavailableAdapter', async () => {
    vi.mocked(getGraphTokenInteractive).mockResolvedValue(null);
    const adapter = await connectGraphAdapter({ ...BASE_SETTINGS, graphClientId: 'client-123' });
    expect(adapter.type).toBe('unavailable');
  });
});
```

6c. Ajouter `connectGraphAdapter` à l'import depuis mailbox-adapter (ligne ~2) :

```typescript
import { OfficeJsAdapter, GraphAdapter, detectAdapter, connectGraphAdapter } from '../src/taskpane/mailbox-adapter';
```

6d. Dans le bloc `describe('UnavailableMailboxAdapter', ...)`, remplacer les deux occurrences de :

```typescript
    vi.mocked(getGraphToken).mockResolvedValue(null);
```

par :

```typescript
    vi.mocked(isNaaSupported).mockReturnValue(true);
    vi.mocked(getGraphTokenSilent).mockResolvedValue(null);
```

- [ ] **Step 7: Créer le test-garde config réelle `tests/mailbox-adapter.real-config.test.ts`**

Ce test n'appelle **pas** `vi.mock('../src/taskpane/config')`, donc il exerce le vrai `GRAPH_CLIENT_ID`. Créer le fichier :

```typescript
import { describe, it, expect, vi, beforeEach } from 'vitest';
import { detectAdapter } from '../src/taskpane/mailbox-adapter';
import { GRAPH_CLIENT_ID } from '../src/taskpane/config';
import type { AddinSettings } from '../src/taskpane/settings';

// office-auth is mocked; config is deliberately NOT mocked so the real shipped
// GRAPH_CLIENT_ID default is exercised (guards EWS reachability on-premises).
vi.mock('../src/taskpane/office-auth', () => ({
  getGraphTokenSilent: vi.fn().mockResolvedValue(null),
  getGraphTokenInteractive: vi.fn(),
  isNaaSupported: vi.fn(() => false),
}));

const BASE_SETTINGS: AddinSettings = {
  baseUrl: 'https://api.openai.com/v1',
  apiKey: 'sk-test',
  model: 'gpt-4o-mini',
  graphClientId: '',
};

describe('detectAdapter with real config', () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it('DetectAdapter_WithRealGraphClientIdAndNaaUnsupported_ReturnsOfficeJsAdapter', async () => {
    // The shipped default must be non-empty for this guard to be meaningful.
    expect(GRAPH_CLIENT_ID).not.toBe('');
    const adapter = await detectAdapter({ ...BASE_SETTINGS, graphClientId: '' });
    expect(adapter.type).toBe('officejs');
  });
});
```

- [ ] **Step 8: Lancer les tests mailbox-adapter, vérifier l'échec de compilation/exécution**

Run: `npm run test -- tests/mailbox-adapter.test.ts tests/mailbox-adapter.real-config.test.ts`
Expected: FAIL — `connectGraphAdapter` n'existe pas encore ; `detectAdapter` ne consulte pas `isNaaSupported`.

- [ ] **Step 9: Implémenter `detectAdapter` + `connectGraphAdapter` + message dans `mailbox-adapter.ts`**

9a. Remplacer l'import (ligne 2) :

```typescript
import { getGraphTokenSilent, getGraphTokenInteractive, isNaaSupported } from "./office-auth";
```

9b. Remplacer la constante `CONNECT_ACCOUNT_MESSAGE` (lignes 7-10) par :

```typescript
const CONNECT_ACCOUNT_MESSAGE =
  "Connect your account to search your mailbox. " +
  "Summarizing, drafting, and replying to the currently open email still work.";
```

9c. Remplacer **toute** la fonction `detectAdapter` par :

```typescript
export async function detectAdapter(settings: AddinSettings): Promise<MailboxAdapter> {
  const clientId = settings.graphClientId || GRAPH_CLIENT_ID;
  // No Graph app configured, or the host has no NAA (on-premises Exchange):
  // use EWS via Office.js. Never trigger interactive auth here (page load).
  if (!clientId || !isNaaSupported()) {
    debugLog("adapter", "officejs (ews)");
    return new OfficeJsAdapter();
  }
  const token = await getGraphTokenSilent(clientId);
  if (token) {
    debugLog("adapter", "graph");
    return new GraphAdapter(`Bearer ${token}`);
  }
  debugLog("adapter", "unavailable (not signed in)");
  return new UnavailableMailboxAdapter();
}

/**
 * Interactive sign-in for Graph. Call ONLY from a user-gesture handler.
 * Returns a GraphAdapter on success, else UnavailableMailboxAdapter.
 */
export async function connectGraphAdapter(settings: AddinSettings): Promise<MailboxAdapter> {
  const clientId = settings.graphClientId || GRAPH_CLIENT_ID;
  const token = await getGraphTokenInteractive(clientId);
  if (token) {
    debugLog("adapter", "graph (connected)");
    return new GraphAdapter(`Bearer ${token}`);
  }
  debugLog("adapter", "unavailable (connect failed)");
  return new UnavailableMailboxAdapter();
}
```

- [ ] **Step 10: Suite complète + tsc + lint**

Run: `npm run test && npx tsc --noEmit && npm run lint`
Expected: tous les tests verts (office-auth 6, mailbox-adapter mis à jour, real-config 1), zéro erreur type, zéro warning lint.

- [ ] **Step 11: Commit**

```bash
git add src/taskpane/office-auth.ts src/taskpane/mailbox-adapter.ts tests/office-auth.test.ts tests/mailbox-adapter.test.ts tests/mailbox-adapter.real-config.test.ts tests/vitest.setup.ts
git commit -m "feat: silent-only auth on load, NAA-gated adapter, interactive connect

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

### Task 2: Bouton « Connecter le compte » dans ChatPanel

**Files:**
- Modify: `src/taskpane/components/ChatPanel.tsx`
- Test: `tests/components/ChatPanel.test.tsx`

**Interfaces:**
- Consumes: `connectGraphAdapter(settings: AddinSettings): Promise<MailboxAdapter>` (Task 1), `detectAdapter` (existant), `loadSettings()` (existant), `MailboxAdapter` avec `type: "graph" | "officejs" | "unavailable"`.
- Produces: (comportement interne du composant — pas d'API publique.)

- [ ] **Step 1: Étendre le mock mailbox-adapter dans le test**

Dans `tests/components/ChatPanel.test.tsx`, remplacer le `vi.mock('../../src/taskpane/mailbox-adapter', ...)` par :

```typescript
vi.mock('../../src/taskpane/mailbox-adapter', () => ({
  detectAdapter: vi.fn().mockResolvedValue({ type: 'officejs' }),
  connectGraphAdapter: vi.fn(),
}));
```

Et compléter l'import correspondant en tête de fichier :

```typescript
import { detectAdapter, connectGraphAdapter } from '../../src/taskpane/mailbox-adapter';
```

- [ ] **Step 2: Écrire les tests qui échouent**

Ajouter dans le `describe('ChatPanel', ...)` :

```typescript
  it('ChatPanel_WhenAdapterUnavailable_ShowsConnectButton', async () => {
    vi.mocked(detectAdapter).mockResolvedValue({ type: 'unavailable' } as never);
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() =>
      expect(screen.queryByRole('button', { name: /connecter le compte/i })).not.toBeNull()
    );
  });

  it('ChatPanel_WhenConnectSucceeds_ShowsFullAccessBadge', async () => {
    vi.mocked(detectAdapter).mockResolvedValue({ type: 'unavailable' } as never);
    vi.mocked(connectGraphAdapter).mockResolvedValue({ type: 'graph' } as never);
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() =>
      expect(screen.queryByRole('button', { name: /connecter le compte/i })).not.toBeNull()
    );
    fireEvent.click(screen.getByRole('button', { name: /connecter le compte/i }));
    await waitFor(() => expect(screen.queryByText(/full access/i)).not.toBeNull());
  });

  it('ChatPanel_WhenConnectFails_ShowsError', async () => {
    vi.mocked(detectAdapter).mockResolvedValue({ type: 'unavailable' } as never);
    vi.mocked(connectGraphAdapter).mockResolvedValue({ type: 'unavailable' } as never);
    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() =>
      expect(screen.queryByRole('button', { name: /connecter le compte/i })).not.toBeNull()
    );
    fireEvent.click(screen.getByRole('button', { name: /connecter le compte/i }));
    await waitFor(() => expect(screen.queryByText(/connexion échouée/i)).not.toBeNull());
  });
```

- [ ] **Step 3: Lancer, vérifier l'échec**

Run: `npm run test -- tests/components/ChatPanel.test.tsx -t "Connect"`
Expected: FAIL — aucun bouton « Connecter le compte » rendu.

- [ ] **Step 4: Implémenter l'UI de connexion dans `ChatPanel.tsx`**

4a. Compléter l'import Fluent UI (ligne 2) pour ajouter `MessageBar`, `MessageBarBody`, `Spinner` :

```typescript
import { Button, Text, Tooltip, Badge, MessageBar, MessageBarBody, Spinner } from "@fluentui/react-components";
```

4b. Compléter l'import mailbox-adapter (ligne 7) :

```typescript
import { detectAdapter, connectGraphAdapter } from "../mailbox-adapter";
```

4c. Ajouter les états locaux après `const [toolStatus, setToolStatus] = useState<string | null>(null);` :

```typescript
  const [connecting, setConnecting] = useState(false);
  const [connectError, setConnectError] = useState<string | null>(null);
```

4d. Ajouter le handler après la fonction `clearChat` :

```typescript
  async function handleConnect() {
    setConnecting(true);
    setConnectError(null);
    try {
      const next = await connectGraphAdapter(loadSettings());
      setAdapter(next);
      if (next.type !== "graph") {
        setConnectError("Connexion échouée. Réessayez.");
      }
    } finally {
      setConnecting(false);
    }
  }
```

4e. Insérer le bandeau de connexion juste après le bloc `{/* Context pill */}` (avant `{/* Message list */}`) :

```tsx
      {/* Connect banner */}
      {adapter?.type === "unavailable" && (
        <div style={{ padding: "8px 12px", flexShrink: 0 }}>
          <MessageBar intent="warning">
            <MessageBarBody>
              Connect your account to search your mailbox.
              {connectError && ` ${connectError}`}
            </MessageBarBody>
            {connecting ? (
              <Spinner size="tiny" />
            ) : (
              <Button size="small" appearance="primary" onClick={() => void handleConnect()}>
                Connecter le compte
              </Button>
            )}
          </MessageBar>
        </div>
      )}
```

- [ ] **Step 5: Lancer les tests ciblés, vérifier le succès**

Run: `npm run test -- tests/components/ChatPanel.test.tsx -t "Connect"`
Expected: PASS (3 tests).

- [ ] **Step 6: Suite complète + tsc + lint**

Run: `npm run test && npx tsc --noEmit && npm run lint`
Expected: tous verts, zéro erreur type, zéro warning lint.

- [ ] **Step 7: Commit**

```bash
git add src/taskpane/components/ChatPanel.tsx tests/components/ChatPanel.test.tsx
git commit -m "feat: inline Connect account button for unavailable mailbox state

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

## Self-Review

**Spec coverage :**
- `getGraphTokenSilent` / `getGraphTokenInteractive` / `isNaaSupported` → Task 1 (Step 4). ✓
- `detectAdapter` gaté NAA + `connectGraphAdapter` → Task 1 (Step 9). ✓
- `CONNECT_ACCOUNT_MESSAGE` reformulé → Task 1 (Step 9b). ✓
- Bouton Connecter inline + états `connecting`/`connectError` → Task 2. ✓
- Mock `isSetSupported` → Task 1 (Step 1). ✓
- Tests office-auth / detectAdapter / connectGraphAdapter / test-garde #8 / ChatPanel → Tasks 1-2. ✓
- Gestion d'erreur (interactif → null → Unavailable → message) → Task 1 (Step 9) + Task 2 (Step 4d). ✓
- Hors périmètre (déconnexion, bouton Settings, manifeste) : non planifié. ✓

**Placeholder scan :** aucun TBD/TODO ; code complet à chaque step.

**Type consistency :** `getGraphTokenSilent(clientId: string): Promise<string|null>`, `getGraphTokenInteractive(clientId: string): Promise<string|null>`, `isNaaSupported(): boolean`, `detectAdapter(settings): Promise<MailboxAdapter>`, `connectGraphAdapter(settings): Promise<MailboxAdapter>` — identiques entre production (Task 1), consommation (Task 2) et mocks de test. `adapter.type` ∈ `{graph, officejs, unavailable}` cohérent avec le badge existant.

**Note badge-cliquable :** le spec mentionnait le badge « Not connected » cliquable en secondaire ; le bandeau MessageBar porte l'action testée. Rendre le badge cliquable est optionnel et non planifié (YAGNI) — le bandeau suffit et est plus visible.
