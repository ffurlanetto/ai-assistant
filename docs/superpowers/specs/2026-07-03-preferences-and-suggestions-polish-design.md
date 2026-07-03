# Design — Reconnexion Graph, préférences de style & refonte des QuickActions

- **Date**: 2026-07-03
- **Auteur**: ffurlanetto (assisté)
- **Statut**: approuvé (design), en attente du plan d'implémentation
- **Branche**: `feat/live-email-context`

## Contexte

Après test de la solution en conditions réelles, trois améliorations sont demandées :

1. **Reconnexion Graph proactive** — aujourd'hui la reconnexion / le re-consentement
   ne sont que *réactifs* : « Connect account » quand l'adapter est `unavailable`, et
   « Grant permission » quand un outil réclame un scope élevé
   (`GraphConsentRequiredError`). Aucun moyen, quand on est **déjà connecté**, de
   forcer une reconnexion, changer de compte, ou élargir volontairement les
   permissions.
2. **Ton / style d'écriture dans les préférences** — le ton et la longueur sont
   aujourd'hui des dropdowns **éphémères** dans le pied de `ChatPanel` qui envoient un
   message « Rewrite… » ponctuel. Le `StyleProfile` persistant existe déjà
   (`settings.ts`) mais n'a **aucune UI d'édition** : il n'est alimenté que par
   « Remember this style » (distillation).
3. **Look & feel des QuickActions** — les 4 actions rapides (Summarize / Draft Reply
   / Suggest Folder / Suggest Tags) sont de simples boutons `outline` plats, jugés
   « trop figés ».

## Objectifs

- Exposer une reconnexion/re-consentement Graph proactive, accessible **rapidement**
  (menu sur le badge du header) **et** de façon détaillée (section Préférences).
- Fournir un **éditeur complet du `StyleProfile`** dans les Préférences, persistant,
  coexistant avec la distillation « Remember this style » et les overrides inline.
- Rafraîchir visuellement les QuickActions (cartes-boutons avec icônes, hover,
  thématisation via tokens Fluent) sans changer le comportement.

## Non-objectifs (YAGNI)

- Pas de QuickActions dynamiques/contextuelles générées par l'IA — on garde les 4
  actions fixes, seul le rendu change.
- Pas de gestion multi-comptes persistée (on s'appuie sur le compte actif MSAL).
- Pas de modification du `manifest.json` : les scopes (`Mailbox.ReadWrite.User`) sont
  déjà déclarés.
- Pas de refonte des citations ni du rendu des messages du chat.

---

## Section 1 — Reconnexion / re-consentement Graph (proactif)

### Couche boundary — `src/taskpane/office-auth.ts`

- Ajouter un paramètre optionnel `prompt?: "select_account" | "consent" | "login"` à
  `getGraphTokenInteractive`, transmis à `acquireTokenPopup({ scopes, prompt })`.
  - `select_account` → sélecteur de compte (reconnexion / changement de compte).
  - `consent` → réaffiche l'écran de consentement (élargir les scopes).
  - Comportement inchangé quand `prompt` est absent (défaut actuel).
- Ajouter `getActiveGraphAccountName(clientId): string | null` — retourne
  `getAllAccounts()[0]?.username` via l'instance MSAL mémoïsée, pour afficher l'email
  connecté. Ne jette jamais ; retourne `null` si indisponible. Aucune donnée sensible
  loggée (A5) — on n'utilise `username` que pour l'affichage UI.

### Adapter — `src/taskpane/mailbox-adapter.ts`

- Ajouter `reconnectGraphAdapter(settings, options: { prompt?; scopes? }): Promise<MailboxAdapter>`
  qui : appelle `getGraphTokenInteractive` avec le `prompt`/`scopes` fournis, puis
  reconstruit un `GraphAdapter` (réutilise la fabrique interne existante partagée avec
  `connectGraphAdapter`/`elevateGraphAdapter`). Dégrade en adapter `unavailable` en cas
  d'échec, comme les fonctions sœurs (jamais de throw non géré).

### Header — `src/taskpane/components/ChatPanel.tsx`

- Le `Badge` d'état devient le déclencheur d'un `Menu` Fluent
  (`Menu` / `MenuTrigger` / `MenuPopover` / `MenuList` / `MenuItem`).
- Contenu du menu :
  - **En-tête** (label non cliquable, `MenuGroupHeader`) : email du compte connecté si
    disponible, sinon omis.
  - **Reconnecter / changer de compte** → `reconnectGraphAdapter(settings, { prompt: "select_account" })`.
  - **Élargir les permissions** → `reconnectGraphAdapter(settings, { prompt: "consent", scopes: FEATURE_SCOPES.mailReadWrite })`.
  - **Gérer dans les Préférences** → `onSettings()`.
- L'affordance « Connect account » existante (état `unavailable`) est conservée : quand
  non connecté, le badge reste un bouton de connexion directe (pas de menu) ; le menu
  n'apparaît qu'une fois connecté (`graph`) ou en accès limité.
- Nouvel état `reconnecting` (spinner sur le badge pendant l'opération), erreurs gérées
  comme `handleConnect` (message générique, aucun détail MSAL exposé).

### Préférences — `src/taskpane/components/SettingsPanel.tsx`

- Nouvelle section **« Accès à la boîte mail »** :
  - Statut de connexion + email du compte actif (`getActiveGraphAccountName`).
  - Boutons : *Reconnecter*, *Changer de compte*, *Ré-accorder les permissions*
    (mêmes appels que le menu du badge).
  - Le champ **Graph client ID** existant est déplacé dans cette section (regroupement
    logique) — mêmes contraintes (override du client id build-time).

---

## Section 2 — Éditeur de style d'écriture

### Nouveau composant — `src/taskpane/components/StyleProfileEditor.tsx`

- Rendu comme section **« Style d'écriture »** de `SettingsPanel` (extrait dans son
  propre composant pour garder `SettingsPanel` focalisé — séparation des
  responsabilités).
- Champs éditables, mappés sur `StyleProfile` (`settings.ts`) :
  | Champ | Contrôle |
  |-------|----------|
  | `tone` | Dropdown (Neutre / Formel / Amical) + saisie libre |
  | `length` | Dropdown (Court / Moyen / Détaillé) |
  | `greeting` | Input |
  | `signature` | Textarea |
  | `language` | Input (ou dropdown court) |
  | `dosAndDonts` | Liste éditable : ajouter / supprimer des lignes |
- Chargé via `loadStyleProfile()` (null → profil vide par défaut).
- Sauvé via `saveStyleProfile()` qui **valide déjà** `MAX_STYLE_PROFILE_BYTES` (2 Ko).
  En cas de dépassement, `MessageBar` d'erreur ; affichage d'un indicateur d'octets
  utilisés / restants pour prévenir avant l'échec.
- **Coexistence** :
  - « Remember this style » (distillation) écrit le même `styleProfile` — après un
    save, l'éditeur reflète la dernière valeur au prochain montage.
  - Les dropdowns **inline** de `ChatPanel` restent inchangés : override **ponctuel**
    d'un brouillon, non persisté.

### Intégration `SettingsPanel`

- La sauvegarde du profil de style est déclenchée par le bouton **Save** existant :
  `handleSave` persiste d'abord les `AddinSettings`, puis le `StyleProfile`.
- L'erreur de budget du profil est catchée et affichée sans faire échouer la
  sauvegarde des settings (ou inversement — ordre à figer dans le plan : settings
  d'abord, puis profil, chaque échec remonté distinctement).

---

## Section 3 — Refonte visuelle des QuickActions

### `src/taskpane/components/QuickActions.tsx`

- Passage d'une ligne de boutons `outline` plats à une **grille 2 colonnes de
  cartes-boutons** compactes.
- Chaque action porte une **icône** (Fluent UI React Icons) + son label :
  | Action | Icône |
  |--------|-------|
  | Summarize | `TextBulletListSquare24Regular` |
  | Draft Reply | `MailEdit24Regular` |
  | Suggest Folder | `Folder24Regular` |
  | Suggest Tags | `Tag24Regular` |
- Style : bordure d'accent subtile, **élévation au hover** (ombre + léger `translateY`),
  transitions douces (`transition` sur `box-shadow`/`transform`), état `disabled`
  atténué (opacité + curseur).
- **Entièrement piloté par les `tokens` Fluent** (couleurs, rayons, ombres) →
  compatible thèmes clair / sombre / contraste élevé. Aucune couleur en dur.
- **Comportement inchangé** : chaque carte reste un `Button`/élément cliquable qui
  appelle `onAction(prompt)`, conserve `Tooltip` + `aria-label`, et respecte l'état
  `disabled` (pas de contexte e-mail → désactivé, tooltip « Open an email first »).

---

## Stratégie de test (Vitest + React Testing Library)

- **`office-auth`** : `getGraphTokenInteractive` transmet bien `prompt` à
  `acquireTokenPopup` (MSAL mocké) ; `getActiveGraphAccountName` retourne l'username ou
  `null`. Nommage `[Subject]_[Scenario]_[ExpectedResult]`.
- **`mailbox-adapter`** : `reconnectGraphAdapter` renvoie un adapter `graph` au succès,
  `unavailable` à l'échec, propage `prompt`/`scopes`.
- **`ChatPanel`** : le menu du badge affiche les items attendus et chaque item déclenche
  le bon appel (`reconnect select_account`, `reconnect consent`, `onSettings`) ; l'état
  `unavailable` conserve le bouton de connexion direct.
- **`StyleProfileEditor`** : édition des champs, save appelle `saveStyleProfile` avec le
  bon objet, erreur de budget affichée, liste do/don'ts ajout/suppression.
- **`SettingsPanel`** : Save persiste settings + profil ; section « Accès boîte mail »
  déclenche les bons handlers ; champ Graph client id toujours fonctionnel.
- **`QuickActions`** : rend icône + label pour chaque action, `onAction` toujours appelé
  avec le bon prompt, état `disabled` respecté.
- Cible : **≥ 80 % de couverture** sur les modules boundary (`office-auth`,
  `mailbox-adapter`).

## Découpage & commits

Trois tranches indépendantes, livrables/commitables séparément :

1. `feat(auth): proactive Graph reconnect/re-consent (badge menu + settings)`
2. `feat(settings): editable writing-style profile in preferences`
3. `refactor(chat): richer QuickActions cards` (ou `feat(chat)` selon l'ampleur)

## Impacts & risques

- **Manifest** : aucun changement (scopes déjà déclarés).
- **Bundle** : ajout d'icônes Fluent + composant éditeur ; impact marginal, sous
  l'exception bundle déjà signée (CLAUDE.md A10).
- **Popups MSAL** : les nouveaux appels interactifs doivent partir d'un **geste
  utilisateur** (clic) sous peine de blocage popup — déjà respecté (handlers de clic).
- **Budget roamingSettings** : l'éditeur de profil peut approcher `MAX_STYLE_PROFILE_BYTES` ;
  validation + feedback d'octets couvrent ce risque.
- **Régression** : le badge change de comportement (menu au lieu de simple clic quand
  connecté) — couvert par tests `ChatPanel`.
