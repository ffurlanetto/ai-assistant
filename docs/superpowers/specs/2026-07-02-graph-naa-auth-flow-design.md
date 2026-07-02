# Design — Refonte du flux d'auth Graph/NAA

**Date** : 2026-07-02
**Statut** : approuvé (design)

## Problème

La revue pré-PR du chantier Graph/NAA (commit `3d9a17b`) a remonté quatre
défauts imbriqués dans le flux d'authentification :

- **#1** — `detectAdapter` calcule `settings.graphClientId || GRAPH_CLIENT_ID`.
  Comme `config.ts` livre un GUID non vide, l'expression est toujours vraie :
  la branche « pas de client ID → EWS » est injoignable en build livré. Un
  utilisateur Exchange **on-premises** (sans Entra/NAA) tombe alors sur
  `UnavailableMailboxAdapter` et perd la recherche mailbox qu'EWS offrait —
  exactement la régression qu'ADR-001 dit éviter.
- **#3** — `getGraphToken` enchaîne `acquireTokenSilent` puis, sur échec,
  `acquireTokenPopup`. Comme `detectAdapter` est appelé au montage du
  `ChatPanel` (hors geste utilisateur), la popup est bloquée par le navigateur ;
  l'utilisateur voit « Not connected » sans comprendre pourquoi.
- **#2** — Le message d'indisponibilité dit « Open Settings and sign in », mais
  `SettingsPanel` n'a aucun bouton de connexion — impasse.
- **#6** — Toute erreur silencieuse (y compris réseau/transitoire) déclenche la
  popup interactive.

ADR-001 pose le cadre : le callback-token EWS est **déprécié sur Exchange
Online** (Graph obligatoire là-bas) mais reste la seule voie pour **Exchange
on-premises**, où NAA n'est pas disponible.

## Décision

Modèle de sélection **gaté sur le support NAA**. Au montage : tentative
**silencieuse uniquement**, jamais de popup. L'authentification interactive
(popup) n'a lieu que depuis un **geste utilisateur** — un bouton « Connecter le
compte » inline dans le chat.

## Architecture

Séparation des couches conservée : tout appel Office.js / MSAL reste dans
`office-auth.ts` et `mailbox-adapter.ts` ; les composants n'appellent que des
fonctions frontière.

### `office-auth.ts`

Scinder `getGraphToken` et ajouter la détection NAA :

- `getGraphTokenSilent(clientId: string): Promise<string | null>`
  `acquireTokenSilent` **uniquement**. Renvoie `null` sur tout échec (pas de
  popup). `null` aussi si `clientId` vide.
- `getGraphTokenInteractive(clientId: string): Promise<string | null>`
  `acquireTokenPopup`, destiné à être appelé depuis un geste utilisateur.
  Renvoie `null` sur popup bloquée / annulée / consentement refusé. `null` si
  `clientId` vide.
- `isNaaSupported(): boolean`
  Enveloppe `Office.context.requirements.isSetSupported("NestedAppAuth", "1.1")`.

`__resetMsalForTests` conservé. Aucune erreur d'auth loguée en clair (déjà
corrigé au commit `bb01253` : `debugLog` avec nom d'erreur seulement).

### `mailbox-adapter.ts`

`detectAdapter` (montage, jamais de popup) :

```
clientId = settings.graphClientId || GRAPH_CLIENT_ID
if (!clientId || !isNaaSupported())  → new OfficeJsAdapter()          // on-prem / EWS  (#1)
token = await getGraphTokenSilent(clientId)
if (token)                           → new GraphAdapter(`Bearer ${token}`)  // ExO connecté
else                                 → new UnavailableMailboxAdapter()      // déconnecté (#3/#6)
```

Nouvelle fonction pour le bouton (geste utilisateur) :

```
connectGraphAdapter(settings: AddinSettings): Promise<MailboxAdapter>
  clientId = settings.graphClientId || GRAPH_CLIENT_ID
  token = await getGraphTokenInteractive(clientId)
  if (token) → new GraphAdapter(`Bearer ${token}`)
  else       → new UnavailableMailboxAdapter()
```

`CONNECT_ACCOUNT_MESSAGE` reformulé : « Connect your account to search your
mailbox. » (le bouton inline gère l'action ; plus de renvoi vers Settings/client
ID).

### `ChatPanel.tsx`

- Nouveaux états locaux : `connecting: boolean`, `connectError: string | null`.
- Quand `adapter.type === "unavailable"` : afficher une `MessageBar`
  (intent `warning`) contenant un bouton **« Connecter le compte »**. Pendant la
  connexion, afficher un `<Spinner>`. Le badge « Not connected » déclenche le
  même handler.
- `handleConnect()` : `connecting = true` → `connectGraphAdapter(loadSettings())`
  → `setAdapter(result)`. Si le résultat est encore `unavailable`,
  `connectError = "Connexion échouée. Réessayez."`. `finally` : `connecting = false`.
- Aucun appel Office.js direct : tout passe par `connectGraphAdapter` /
  `detectAdapter`.

## Flux

1. Montage → `detectAdapter(loadSettings())`.
2. NAA non supporté (ou pas de clientId) → `OfficeJsAdapter` (EWS, on-prem).
3. NAA supporté + token silencieux → `GraphAdapter` (ExO connecté).
4. NAA supporté sans token → `UnavailableMailboxAdapter` → le `ChatPanel`
   affiche la MessageBar « Connecter le compte ».
5. Clic « Connecter » → `connectGraphAdapter` → `getGraphTokenInteractive`
   (popup, geste utilisateur) → succès : `GraphAdapter` ; échec : reste
   `Unavailable` + message d'erreur.

## Gestion d'erreur

`getGraphTokenInteractive` renvoie `null` sur popup bloquée/annulée/refus →
`connectGraphAdapter` renvoie `UnavailableMailboxAdapter` → `ChatPanel` affiche
`connectError` dans la MessageBar. Jamais d'exception non gérée. Les erreurs
d'auth ne sont pas loguées en clair.

## Tests

- `tests/vitest.setup.ts` : ajouter `Office.context.requirements.isSetSupported`
  au mock global.
- `tests/office-auth.test.ts` :
  - `GetGraphTokenSilent_WhenAcquireSucceeds_ReturnsToken`
  - `GetGraphTokenSilent_WhenAcquireFails_ReturnsNullWithoutPopup` (assert
    `acquireTokenPopup` jamais appelé)
  - `GetGraphTokenSilent_WhenNoClientId_ReturnsNull`
  - `GetGraphTokenInteractive_WhenPopupSucceeds_ReturnsToken`
  - `GetGraphTokenInteractive_WhenPopupFails_ReturnsNull`
  - `IsNaaSupported_DelegatesToIsSetSupported`
- `tests/mailbox-adapter.test.ts` :
  - `DetectAdapter_WhenNaaUnsupported_ReturnsOfficeJsAdapter`
  - `DetectAdapter_WhenNaaSupportedAndSilentToken_ReturnsGraphAdapter`
  - `DetectAdapter_WhenNaaSupportedAndNoToken_ReturnsUnavailableAdapter`
  - `DetectAdapter_WhenNoClientId_ReturnsOfficeJsAdapter`
  - `DetectAdapter_WithRealGraphClientIdAndNaaUnsupported_ReturnsOfficeJsAdapter`
    (config **non mockée** — garde la joignabilité EWS, ferme #8)
  - `ConnectGraphAdapter_WhenInteractiveToken_ReturnsGraphAdapter`
  - `ConnectGraphAdapter_WhenInteractiveFails_ReturnsUnavailableAdapter`
- `tests/components/ChatPanel.test.tsx` :
  - `ChatPanel_WhenAdapterUnavailable_ShowsConnectButton`
  - `ChatPanel_WhenConnectSucceeds_ShowsFullAccessBadge`
  - `ChatPanel_WhenConnectFails_ShowsError`

## Hors périmètre (YAGNI)

- Bouton de déconnexion.
- Bouton « Connecter » dans `SettingsPanel`.
- Distinction fine erreurs réseau vs auth au-delà du `null`.
- Manifeste : le faux positif `builtInGroupId` du validateur est un problème
  d'outillage pré-existant, traité séparément.
