# Release & déploiement — ai-assistant

Guide de mise en production de l'add-in Outlook `ai-assistant`.

> Contexte d'authentification : l'add-in accède à la boîte mail via **Microsoft Graph** avec **Nested App Authentication (NAA)**. L'ancien chemin EWS/callback-token est déprécié (voir [ADR-001](adr/ADR-001-naa-graph-replaces-ews-callback-tokens.md)). L'ID d'application Entra est codé en dur dans `src/taskpane/config.ts` (`GRAPH_CLIENT_ID`) — c'est un identifiant **public**, pas un secret.

---

## Vue d'ensemble

Un add-in Office = **des fichiers statiques (HTML/JS/CSS) servis en HTTPS** + **un manifeste** qui pointe vers ces fichiers et est distribué aux utilisateurs. Déployer consiste donc à :

1. Produire le bundle de production (`npm run build` → `dist/`).
2. Héberger `dist/` derrière un domaine **HTTPS**.
3. Repointer le manifeste **et** l'app Entra sur ce domaine de production.
4. Distribuer le manifeste aux utilisateurs.
5. Valider.

```
Code → dist/ (build) → Hébergement HTTPS → Manifeste (URLs prod) → Distribution → Utilisateurs
                                    ↑
                          App Entra (redirect URIs prod)
```

---

## Prérequis

- Un **domaine HTTPS** de production (ex. `https://ai-assistant.contoso.com`).
- Accès à l'**app Entra** `4d32d9e5-7cec-4606-abf0-6bf660e92fef` (portail [entra.microsoft.com](https://entra.microsoft.com)).
- Selon le canal de distribution :
  - **Interne** : droits admin sur le **Centre d'administration Microsoft 365**.
  - **Public** : un compte **Partner Center** (Microsoft Marketplace / AppSource).

---

## Renommer l'add-in

Le nom « AI Assistant » vit à deux endroits distincts (voir plan
`docs/superpowers/plans/2026-07-02-app-name-and-logo.md`) :

| Périmètre | Configurable au runtime ? | Mécanisme |
|---|---|---|
| Nom dans l'UI du volet (en-tête, titre d'onglet) | ✅ oui | `config.json` (`appName`), lu au boot — voir la section [Configuration d'organisation](#configuration-dorganisation-configjson) |
| Nom au niveau Outlook (ruban, bouton, fiche add-in) | ❌ non | `manifest.json` statique → script de renommage, **avant build** |

Pour un renommage permanent (marque blanche, fork), lancer avant `npm run build` :

```bash
bash scripts/rename-addin.sh "Acme Mail AI"
```

Le script réécrit dans `manifest.json` : `name.short`, `name.full`,
`description.full`, les labels de groupe du ruban, les libellés et tooltips
des boutons — et met à jour `DEFAULT_APP_NAME` dans `src/taskpane/config.ts`
(et `config.json` s'il existe déjà à la racine). Idempotent : relancer avec le
même nom ne change rien ; relancer avec un nom différent réécrit proprement le
nom précédent. Valider ensuite avec `npx office-addin-manifest validate manifest.json`.

---

## Étape 1 — Build de production

```bash
npm run build
```

Génère le bundle minifié dans `dist/`. C'est **le contenu de `dist/`** qui est mis en ligne, jamais le code source.

---

## Étape 2 — Hébergement HTTPS

Déposer `dist/` sur n'importe quel hébergement statique **HTTPS** :

- Azure Static Web Apps
- Cloudflare Pages
- Netlify
- AWS S3 + CloudFront
- …

Contraintes :

- **HTTPS obligatoire** — Office refuse de charger un add-in en HTTP.
- **`office.js` reste servi depuis le CDN Microsoft** (`https://appsforoffice.microsoft.com/lib/1/hosted/office.js`) — ne jamais le bundler (CLAUDE.md B6).
- Définir un en-tête **CSP** côté serveur (éviter `unsafe-inline` si possible, cf. B3).

---

## Étape 3 — Repointer le manifeste et l'app Entra sur la prod

### 3a. `manifest.json`

Remplacer **toutes** les occurrences de `https://localhost:3000/...` par le domaine de production :

- Les URLs de source (`sourceLocation`, page de commandes, task pane).
- Les URLs d'icônes.
- `validDomains` — conserver les domaines d'auth déjà présents :

```json
"validDomains": ["your-domain.com", "graph.microsoft.com", "login.microsoftonline.com"]
```

### 3b. App Entra — redirect URIs de production

Portail Entra → l'app `4d32d9e5-…` → **Authentication** → **Single-page application**, ajouter (en plus des URIs localhost) :

```
brk-multihub://your-domain.com          ← origine seule, pas de chemin, schéma brk-multihub://
https://your-domain.com/taskpane.html
```

- Garder le type de comptes **multi-tenant**.
- `GRAPH_CLIENT_ID` (dans le code) **ne change pas** — c'est la même app.
- Permissions déléguées requises : **`Mail.Read`**, **`User.Read`**.

---

## Étape 4 — Distribution

| Canal | Quand l'utiliser | Comment |
|---|---|---|
| **Centre d'admin M365 → Applications intégrées** (Centralized Deployment) | Votre organisation / usage interne | L'admin téléverse `manifest.json` et l'affecte à des utilisateurs/groupes |
| **Microsoft Marketplace (AppSource)** via Partner Center | Public / autres organisations | Soumission à validation : URL de confidentialité, URL de support, captures d'écran requises |
| **Sideload** | Tests uniquement | Téléversement manuel du manifeste |

### Consentement (multi-tenant)

L'app étant multi-tenant avec la permission **déléguée** `Mail.Read`, chaque utilisateur consent **une fois** à la première utilisation. Le token ne donne accès qu'à la **propre** boîte de l'utilisateur signé.

Exception : si un tenant a **désactivé le consentement utilisateur**, un **admin** de ce tenant doit accorder le consentement une fois. On peut lui fournir une URL d'admin-consent :

```
https://login.microsoftonline.com/organizations/v2.0/adminconsent?client_id=4d32d9e5-7cec-4606-abf0-6bf660e92fef&scope=offline_access openid profile Mail.Read User.Read&redirect_uri=https://your-domain.com/taskpane.html
```

> La page `redirect_uri` doit figurer dans les redirect URIs SPA de l'app, à côté du `brk-multihub`.

---

## Étape 5 — Validation finale

```bash
npx office-addin-manifest validate manifest.json   # doit passer
```

Tester sur les surfaces cibles (CLAUDE.md B6) :

- Outlook sur le web (Edge/Chrome)
- Outlook (new) / Microsoft 365 sous Windows
- Outlook sous Mac

Vérifier le badge d'accès dans le panneau :

- **Full access** → NAA/Graph opérationnel.
- **Not connected** → l'ID client résout mais le token échoue (consentement/redirect).
- **Limited access** → aucun ID client (repli EWS).

---

## Configuration d'organisation (`config.json`)

Une entreprise peut **imposer** les paramètres AI provider (URL de base, clé API, modèle) et
**verrouiller/masquer** les champs correspondants dans Settings, sans rebuild du bundle.

### Comment ça marche

Le manifeste n'offre pas de canal standard pour injecter de la configuration runtime dans le JS
du task pane. Le mécanisme retenu est une **config d'organisation hébergée à la même origine** que
l'add-in : au démarrage, le task pane tente `fetch("/config.json")` (voir `src/taskpane/policy.ts`).
Absence de fichier, erreur réseau ou JSON invalide → repli silencieux sur `{}` (aucune policy), puis
sur les valeurs par défaut de build (`src/taskpane/config.ts`) — jamais de crash.

### Déployer une policy

1. Copier `public/config.json.example` (inclus dans `dist/` par le build) vers `config.json`.
2. Éditer les champs à imposer :

```json
{
  "baseUrl": "https://api.your-org.com/v1",
  "model": "gpt-4o-mini",
  "locked": ["baseUrl", "model"],
  "hidden": ["apiKey"]
}
```

3. Déposer ce `config.json` **à la racine** de l'hébergement, à côté de `taskpane.html`.

### Effets `locked` / `hidden`

| Champ | `locked` | `hidden` |
|---|---|---|
| Comportement | Champ affiché en lecture seule dans Settings ; valeur imposée conservée à la sauvegarde | Champ non affiché du tout (implique `locked`) |
| Résolution | policy imposée > override utilisateur (`roamingSettings`) > défaut `config.ts` | idem |

Un bandeau « Some settings are managed by your organization » s'affiche dans Settings dès qu'au
moins un champ est imposé, verrouillé ou masqué.

### Avertissement sécurité

Un token/clé API imposé via `config.json` reste **visible côté client** (requêtes réseau, DevTools) —
c'est une commodité de déploiement, pas un secret protégé. Pour un vrai secret, proxifier les appels
AI via un backend d'entreprise (hors périmètre de cette fonctionnalité).

---

## Versionnage & rollback

- Incrémenter `version` dans `manifest.json` à **chaque** release.
- Le déploiement de nouveau code = republier `dist/` sur l'hébergement (les URLs du manifeste ne changent pas entre deux versions de code sur le même domaine → pas besoin de redistribuer le manifeste sauf si les URLs, permissions ou version changent).
- **Rollback** : redéployer le `dist/` de la version précédente sur l'hébergement. Si le manifeste a changé (permissions/URLs), redistribuer l'ancien manifeste.

---

## Dépannage

| Symptôme | Cause probable | Action |
|---|---|---|
| Badge **Not connected**, « The operation attempt is invalid » | Redirect `brk-multihub://<domaine>` absent, ou host sans support NAA | Ajouter le redirect SPA ; vérifier `Office.context.requirements.isSetSupported("NestedAppAuth","1.1")` |
| Popup de consentement puis échec | Tenant sans consentement utilisateur | Fournir l'URL d'admin-consent (étape 4) |
| Badge **Limited access** | `GRAPH_CLIENT_ID` vide dans le build | Renseigner `src/taskpane/config.ts` puis rebuild |
| Task pane blanc | Certif HTTPS / CSP / mauvaise URL manifeste | Vérifier l'hébergement HTTPS et les URLs du manifeste |
| Validation manifeste échoue | Propriété `builtInGroupId` invalide | Corriger le groupe de ruban dans `manifest.json` |

Pour du diagnostic fin côté auth : activer les logs dans la console du task pane —

```js
localStorage.aiAssistantDebug = "1"
```

puis recharger et lire les lignes `[ai-assistant:adapter]` / `[ai-assistant:auth:*]`.

---

## Références

- [ADR-001 — NAA + Graph remplace EWS/callback tokens](adr/ADR-001-naa-graph-replaces-ews-callback-tokens.md)
- [Enable SSO with nested app authentication](https://learn.microsoft.com/office/dev/add-ins/develop/enable-nested-app-authentication-in-your-add-in)
- [Publish an add-in that requires admin consent](https://learn.microsoft.com/office/dev/add-ins/publish/publish-nested-app-auth-add-in)
- [Deploy add-ins in the Microsoft 365 admin center](https://learn.microsoft.com/microsoft-365/admin/manage/manage-deployment-of-add-ins)
- Commandes du projet : CLAUDE.md §B4 · Workflow de déploiement : §B8
