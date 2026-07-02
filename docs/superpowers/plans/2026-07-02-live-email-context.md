# Live Email Context Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Rafraîchir le contexte email du LLM en direct quand l'utilisateur sélectionne ou ouvre un autre mail, via l'événement Outlook `ItemChanged`.

**Architecture:** Deux fonctions frontière dans `office-mail.ts` enveloppent `addHandlerAsync` / `removeHandlerAsync` pour `Office.EventType.ItemChanged`. `ChatPanel` enregistre au montage un handler qui rappelle `getEmailContext()` et met à jour l'état `emailContext` ; nettoyage au démontage. La pastille de contexte et `buildSystemPrompt` (déjà branchés sur `emailContext`) reflètent alors toujours le mail courant.

**Tech Stack:** TypeScript · React 18 · Office.js (Outlook) · Vitest + React Testing Library.

## Global Constraints

- Aucun appel Office.js hors de `office-mail.ts` (frontière) — les composants n'importent jamais Office directement.
- Office.js mocké au niveau module en test ; pas de runtime Office réel en CI.
- Requirement set Outlook minimum 1.5.
- Nommage des tests : `[Subject]_[Scenario]_[ExpectedResult]`.
- `npm run test`, `npm run lint`, `npx tsc --noEmit` verts avant tout commit.
- Ne jamais logger de données sensibles (contenu email, PII).

## Fichiers touchés

- `src/taskpane/office-mail.ts` — ajout de `addItemChangedHandler` / `removeItemChangedHandler`.
- `src/taskpane/components/ChatPanel.tsx` — abonnement/désabonnement dans le `useEffect` de montage.
- `tests/vitest.setup.ts` — mock `addHandlerAsync` / `removeHandlerAsync` + `EventType`.
- `tests/office-mail.test.ts` — tests des deux nouvelles fonctions frontière.
- `tests/components/ChatPanel.test.tsx` — test de rafraîchissement de la pastille sur `ItemChanged`.

---

### Task 1: Fonctions frontière `ItemChanged` dans `office-mail.ts`

**Files:**
- Modify: `src/taskpane/office-mail.ts`
- Modify: `tests/vitest.setup.ts`
- Test: `tests/office-mail.test.ts`

**Interfaces:**
- Consumes: `Office.context.mailbox.addHandlerAsync`, `removeHandlerAsync`, `Office.EventType.ItemChanged` (Office.js).
- Produces:
  - `addItemChangedHandler(handler: () => void): void`
  - `removeItemChangedHandler(): void`

  Note : `Office.context.mailbox.removeHandlerAsync` (surface Mailbox) ne supporte
  pas de filtre par handler — il retire tous les handlers de l'événement. On ne
  passe donc pas de handler et `removeItemChangedHandler` ne prend aucun argument.

- [ ] **Step 1: Étendre le mock Office (setup) pour supporter les handlers**

Dans `tests/vitest.setup.ts`, ajouter au niveau du `mailbox` les fonctions et exposer `EventType`.

Ajouter la clé `EventType` dans l'objet `Office` (à côté de `HostType`) :

```typescript
  EventType: { ItemChanged: 'olkItemSelectedChanged' },
```

Et dans `context.mailbox`, à côté de `item`, ajouter :

```typescript
      addHandlerAsync: vi.fn(),
      removeHandlerAsync: vi.fn(),
```

- [ ] **Step 2: Écrire les tests qui échouent**

Créer/compléter `tests/office-mail.test.ts` avec :

```typescript
import { describe, it, expect, vi, beforeEach } from 'vitest';
import { addItemChangedHandler, removeItemChangedHandler } from '../src/taskpane/office-mail';

describe('office-mail ItemChanged handlers', () => {
  beforeEach(() => {
    vi.clearAllMocks();
  });

  it('addItemChangedHandler_WhenCalled_RegistersItemChangedHandler', () => {
    const handler = vi.fn();
    addItemChangedHandler(handler);

    const addMock = vi.mocked(Office.context.mailbox.addHandlerAsync);
    expect(addMock).toHaveBeenCalledTimes(1);
    expect(addMock.mock.calls[0][0]).toBe(Office.EventType.ItemChanged);
    expect(addMock.mock.calls[0][1]).toBe(handler);
  });

  it('removeItemChangedHandler_WhenCalled_UnregistersItemChangedHandler', () => {
    removeItemChangedHandler();

    const removeMock = vi.mocked(Office.context.mailbox.removeHandlerAsync);
    expect(removeMock).toHaveBeenCalledTimes(1);
    expect(removeMock.mock.calls[0][0]).toBe(Office.EventType.ItemChanged);
    expect(removeMock.mock.calls[0]).toHaveLength(1);
  });
});
```

- [ ] **Step 3: Lancer les tests, vérifier l'échec**

Run: `npm run test -- tests/office-mail.test.ts`
Expected: FAIL — `addItemChangedHandler is not a function` (export absent).

- [ ] **Step 4: Implémenter les fonctions frontière**

Ajouter à la fin de `src/taskpane/office-mail.ts` :

```typescript
/** Register a handler fired when the selected/opened mail item changes. */
export function addItemChangedHandler(handler: () => void): void {
  Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, handler);
}

/**
 * Remove all ItemChanged handlers. The Mailbox API does not support removing a
 * single handler; since the add-in registers only one, this is equivalent.
 */
export function removeItemChangedHandler(): void {
  Office.context.mailbox.removeHandlerAsync(Office.EventType.ItemChanged);
}
```

- [ ] **Step 5: Lancer les tests, vérifier le succès**

Run: `npm run test -- tests/office-mail.test.ts`
Expected: PASS (2 tests).

- [ ] **Step 6: Type check + lint**

Run: `npx tsc --noEmit && npm run lint`
Expected: zéro erreur, zéro warning.

- [ ] **Step 7: Commit**

```bash
git add src/taskpane/office-mail.ts tests/office-mail.test.ts tests/vitest.setup.ts
git commit -m "feat: add ItemChanged handler boundary functions in office-mail

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

### Task 2: Abonnement live dans `ChatPanel`

**Files:**
- Modify: `src/taskpane/components/ChatPanel.tsx:36-41`
- Test: `tests/components/ChatPanel.test.tsx`

**Interfaces:**
- Consumes: `addItemChangedHandler(handler: () => void): void`, `removeItemChangedHandler(): void` (Task 1), `getEmailContext(): Promise<EmailContext | null>` (existant).
- Produces: (aucune nouvelle API publique — comportement interne du composant.)

- [ ] **Step 1: Étendre le mock du module office-mail dans le test**

Dans `tests/components/ChatPanel.test.tsx`, remplacer le `vi.mock` d'`office-mail` (lignes 7-9) par une version qui expose aussi les handlers et capture le handler enregistré :

```typescript
vi.mock('../../src/taskpane/office-mail', () => ({
  getEmailContext: vi.fn().mockResolvedValue(null),
  addItemChangedHandler: vi.fn(),
  removeItemChangedHandler: vi.fn(),
}));
```

Et compléter l'import (ligne 29) :

```typescript
import {
  getEmailContext,
  addItemChangedHandler,
  removeItemChangedHandler,
} from '../../src/taskpane/office-mail';
```

- [ ] **Step 2: Écrire le test qui échoue**

Ajouter dans le `describe('ChatPanel', ...)` :

```typescript
  it('ChatPanel_WhenItemChanges_RefreshesContextPill', async () => {
    vi.mocked(getEmailContext).mockResolvedValue({
      subject: 'First subject',
      from: 'a@corp.com',
      body: 'First body.',
    });

    wrap(<ChatPanel onSettings={onSettings} />);
    await waitFor(() => expect(screen.queryByText(/First subject/)).not.toBeNull());

    // A handler must have been registered on mount.
    expect(addItemChangedHandler).toHaveBeenCalledTimes(1);
    const registeredHandler = vi.mocked(addItemChangedHandler).mock.calls[0][0];

    // Simulate the user selecting a different email.
    vi.mocked(getEmailContext).mockResolvedValue({
      subject: 'Second subject',
      from: 'b@corp.com',
      body: 'Second body.',
    });
    registeredHandler();

    await waitFor(() => expect(screen.queryByText(/Second subject/)).not.toBeNull());
    expect(screen.queryByText(/First subject/)).toBeNull();
  });
```

Ajouter aussi `addItemChangedHandler`, `removeItemChangedHandler` aux resets si besoin ; `vi.clearAllMocks()` (ligne 41) les couvre déjà.

- [ ] **Step 3: Lancer le test, vérifier l'échec**

Run: `npm run test -- tests/components/ChatPanel.test.tsx -t RefreshesContextPill`
Expected: FAIL — `addItemChangedHandler` jamais appelé (0 fois) car le composant ne s'abonne pas encore.

- [ ] **Step 4: Implémenter l'abonnement dans le composant**

Dans `src/taskpane/components/ChatPanel.tsx`, ajouter les imports depuis `office-mail` (ligne 6) :

```typescript
import { getEmailContext, addItemChangedHandler, removeItemChangedHandler } from "../office-mail";
```

Remplacer le `useEffect` de montage (lignes 36-41) par :

```typescript
  useEffect(() => {
    void Promise.all([detectAdapter(loadSettings()), getEmailContext()]).then(([det, ctx]) => {
      setAdapter(det);
      setEmailContext(ctx);
    });

    const refreshContext = () => {
      void getEmailContext().then(ctx => setEmailContext(ctx));
    };
    addItemChangedHandler(refreshContext);
    return () => removeItemChangedHandler();
  }, []);
```

- [ ] **Step 5: Lancer le test ciblé, vérifier le succès**

Run: `npm run test -- tests/components/ChatPanel.test.tsx -t RefreshesContextPill`
Expected: PASS.

- [ ] **Step 6: Suite complète + type check + lint**

Run: `npm run test && npx tsc --noEmit && npm run lint`
Expected: tous les tests verts, zéro erreur type, zéro warning lint.

- [ ] **Step 7: Commit**

```bash
git add src/taskpane/components/ChatPanel.tsx tests/components/ChatPanel.test.tsx
git commit -m "feat: refresh email context live on ItemChanged in ChatPanel

Co-Authored-By: Claude Opus 4.8 <noreply@anthropic.com>"
```

---

## Self-Review

**Spec coverage :**
- Fonctions frontière `add/removeItemChangedHandler` → Task 1. ✓
- Abonnement/désabonnement dans `ChatPanel` → Task 2. ✓
- Mock `addHandlerAsync`/`removeHandlerAsync` + `EventType` → Task 1 Step 1. ✓
- Tests office-mail → Task 1 ; test pastille sur ItemChanged → Task 2. ✓
- Flux null (pas de sélection) : couvert par le comportement existant de `getEmailContext` renvoyant `null` ; pas de code nouveau requis. ✓
- Hors périmètre (enrichissement EmailContext, mode compose) : non planifié. ✓

**Placeholder scan :** aucun TBD/TODO ; tout le code des steps est complet.

**Type consistency :** `addItemChangedHandler(handler: () => void)` / `removeItemChangedHandler(handler: () => void)` identiques entre Task 1 (production) et Task 2 (consommation) et les tests.
