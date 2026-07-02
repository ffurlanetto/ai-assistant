# Design — Contexte email en direct sur `ItemChanged`

**Date** : 2026-07-02
**Statut** : approuvé (design)

## Problème

`ChatPanel` récupère le mail courant une seule fois, au montage
(`useEffect(..., [])`). Depuis que le volet est épinglable et s'ouvre sans
message sélectionné, changer de mail (sélection ou ouverture) ne rafraîchit pas
`emailContext` : il reste périmé, ou `null` si le volet a été ouvert sans
sélection. Résultat : le LLM ne reçoit pas le bloc `[CURRENT EMAIL]` du mail
réellement affiché.

L'infrastructure existe déjà : `EmailContext` (`office-mail.ts`), le bloc
`[CURRENT EMAIL]` dans `buildSystemPrompt` (`agent-loop.ts`) et la pastille de
contexte (`ChatPanel.tsx`). Il manque uniquement l'abonnement à l'événement
`ItemChanged` d'Outlook.

## Décision

Mise à jour **live** : s'abonner à `Office.EventType.ItemChanged`. Dès que
l'utilisateur sélectionne ou ouvre un autre mail, le contexte et la pastille se
mettent à jour automatiquement, sans recharger le volet.

## Architecture

La séparation des couches est conservée : tout appel Office.js reste dans
`office-mail.ts`, aucun composant n'importe Office directement.

### `office-mail.ts` — frontière Office.js

Deux nouvelles fonctions exportées :

- `addItemChangedHandler(handler: () => void): void`
  → `Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, handler)`
- `removeItemChangedHandler(handler: () => void): void`
  → `Office.context.mailbox.removeHandlerAsync(Office.EventType.ItemChanged, { handler })`

Le handler transmis par le composant ne reçoit aucun argument Office : il se
contente de rappeler `getEmailContext()`.

### `ChatPanel.tsx`

Dans le `useEffect` de montage, après le chargement initial du contexte :
enregistrer un handler qui réexécute `getEmailContext()` puis
`setEmailContext(ctx)`. Nettoyage via `removeItemChangedHandler` au démontage.

La pastille de contexte (déjà branchée sur `emailContext`) et le prompt système
(construit à chaque envoi via `buildSystemPrompt`) reflètent alors toujours le
mail courant.

## Flux

1. L'utilisateur sélectionne / ouvre un mail.
2. Outlook émet `ItemChanged`.
3. Le handler appelle `getEmailContext()`.
4. `setEmailContext(ctx)` met à jour l'état.
5. Pastille rafraîchie ; le prochain message inclut un bloc `[CURRENT EMAIL]` à
   jour.

Sans sélection, `getEmailContext()` renvoie `null` : pastille masquée, aucun
bloc email injecté.

## Gestion d'erreur

`getEmailContext()` avale déjà ses erreurs et renvoie `null`. Comportement
inchangé : un mail illisible masque simplement le contexte, sans crash.

## Tests

- `tests/vitest.setup.ts` : ajouter `addHandlerAsync` / `removeHandlerAsync` au
  mock `mailbox`, et `EventType: { ItemChanged: 'olkItemSelectedChanged' }`.
- `tests/office-mail.test.ts` : `addItemChangedHandler` /
  `removeItemChangedHandler` appellent l'API Office avec
  `Office.EventType.ItemChanged`.
- `tests/components/ChatPanel.test.tsx` :
  `ChatPanel_WhenItemChanges_RefreshesContextPill` — monter, capturer le handler
  enregistré, changer la valeur renvoyée par `getEmailContext`, invoquer le
  handler, vérifier l'apparition de la nouvelle pastille.

## Hors périmètre (YAGNI)

- Enrichir `EmailContext` (destinataires, date, pièces jointes).
- Contexte en mode compose.

On conserve les champs actuels : sujet, expéditeur, corps.
