# Analyse de conformité au règlement (UE) 2024/1689 (« AI Act ») — ai-assistant

**Date :** 2026-09-04
**Objet :** qualification de l'add-in Outlook `ai-assistant` au regard de l'AI Act, identification des obligations applicables au projet (fournisseur du système) et à l'organisation qui le déploie (déployeur), écarts et recommandations.
**Base de l'analyse :** code source et documentation du dépôt à la date ci-dessus, complétés par l'[audit de sécurité](audit-securite-2026-09-04.md) du même jour.

> ⚠️ Ce document est une analyse technique de conformité, pas un avis juridique. Il doit être validé par le DPO / la direction juridique de l'organisation déployante avant d'être opposé à un tiers. Les références d'articles renvoient au texte publié au JOUE le 12 juillet 2024.

---

## 1. Synthèse

| Question | Réponse |
|----------|---------|
| L'add-in est-il un « système d'IA » (art. 3, pt 1) ? | **Oui.** Il produit des résumés, brouillons, classifications et actions sur la boîte mail à partir d'un modèle d'IA à usage général tiers (OpenAI-compatible). |
| Pratique interdite (art. 5) ? | **Non**, sous réserve de ne jamais ajouter d'inférence d'émotions de l'expéditeur (voir § 4.1). |
| Système à haut risque (art. 6 / annexe III) ? | **Non** dans l'usage prévu (assistance personnelle sur sa propre boîte mail). Point de vigilance : tout usage RH/évaluation des personnes ferait basculer la qualification (§ 4.2). |
| Obligations de transparence (art. 50) ? | **Oui, applicables depuis le 2 août 2026.** Art. 50(1) : conforme de fait, à expliciter. Art. 50(2) (marquage du texte généré) : **non couvert** aujourd'hui (§ 4.3). |
| Exemption open source (art. 2, § 12) ? | Partielle : elle ne dispense pas des art. 5, 50 et des obligations haut risque. |
| Niveau de conformité global | **Bon socle, deux écarts à traiter** : marquage du contenu généré (R1, R2) et notice de transparence / usage prévu (R3). Les mécanismes de contrôle humain et de protection des données vont au-delà du minimum exigé pour un système à risque limité. |

---

## 2. Calendrier d'application pertinent

| Disposition | Applicable depuis |
|-------------|-------------------|
| Art. 5 — pratiques interdites ; art. 4 — maîtrise de l'IA | 2 février 2025 |
| Chap. V — modèles d'IA à usage général (art. 53-55) | 2 août 2025 |
| Art. 50 — transparence ; gouvernance ; sanctions | **2 août 2026** |
| Annexe III — haut risque (si qualification changeait) | 2 août 2026 |
| Annexe I — haut risque « produits réglementés » | 2 août 2027 |

À la date de cette analyse, **toutes les obligations potentiellement applicables à ce projet sont en vigueur.**

---

## 3. Qualification et rôles

### 3.1 Système d'IA

L'art. 3, pt 1 définit un système d'IA comme un système automatisé qui, à partir des entrées reçues, **déduit** comment produire des résultats (prédictions, contenus, recommandations, décisions) pouvant influencer l'environnement. L'add-in combine :
- un modèle de langage tiers (`ai-client.ts`, endpoint `/chat/completions` configurable) ;
- une orchestration d'outils (`agent-loop.ts`) qui lit la boîte mail et écrit dedans (déplacements, catégories, création d'événements, brouillons) ;
- des classifieurs (urgence / intention, `insights.ts` ; triage par règles, `triage.ts`).

L'ensemble « add-in + modèle configuré » constitue un système d'IA. Le modèle seul est un **modèle d'IA à usage général** (art. 3, pt 63) dont le fournisseur (OpenAI, Mistral, hébergeur Ollama…) porte les obligations du chapitre V — hors périmètre de ce projet.

### 3.2 Rôles

| Acteur | Rôle AI Act | Obligations principales |
|--------|-------------|-------------------------|
| `ffurlanetto` / projet (licence MIT, ADR-004) | **Fournisseur** du système d'IA (art. 3, pt 3) — il développe le système et le met à disposition sous son nom | Art. 50(1) et 50(2) ; codes de conduite volontaires (art. 95) |
| Organisation qui installe l'add-in pour ses utilisateurs | **Déployeur** (art. 3, pt 4) | Art. 4 (maîtrise de l'IA du personnel) ; art. 50(1) information des personnes ; RGPD (voir § 6) |
| Fournisseur du modèle configuré | Fournisseur de modèle GPAI | Art. 53-55 (documentation, droit d'auteur, risque systémique) |
| Utilisateur final | Personne physique interagissant avec le système | Destinataire des informations de transparence |

**Cas particulier — modification substantielle (art. 25).** Un déployeur qui modifie l'usage prévu (ex. brancher l'add-in sur des boîtes partagées pour superviser des équipes) ou qui remplace le prompt système par une logique d'évaluation des personnes devient fournisseur à son tour, avec la qualification de risque réévaluée.

### 3.3 Exemption open source (art. 2, § 12)

Le règlement ne s'applique pas aux systèmes d'IA publiés sous licence libre **sauf** s'ils sont mis sur le marché comme systèmes à haut risque, ou relèvent des art. 5 ou 50. L'add-in relevant de l'art. 50, l'exemption n'écarte pas les obligations de transparence.

---

## 4. Classification du risque

### 4.1 Pratiques interdites (art. 5) — non concerné, avec un garde-fou

Aucune fonctionnalité ne relève de l'art. 5 : pas de manipulation subliminale, pas de notation sociale, pas d'identification biométrique.

**Garde-fou à maintenir — art. 5, § 1, f) :** l'inférence des **émotions** d'une personne physique **sur le lieu de travail** est interdite. Le classifieur d'insights (`insights.ts`) infère l'urgence et l'intention **de l'email** (« ce que ce message attend de vous »), pas l'état émotionnel de l'expéditeur. Cette frontière doit rester explicite : ne pas ajouter de « détection de ton / sentiment de l'expéditeur » ni de score d'humeur par correspondant. Le vocabulaire de sortie fermé (`urgency`, `actions`, `asks`, `intent`) est ici une protection utile — le conserver.

### 4.2 Haut risque (art. 6, annexe III) — non concerné dans l'usage prévu

L'annexe III, point 4 (emploi) vise les systèmes utilisés pour le recrutement, les décisions sur les conditions de travail, **l'attribution des tâches sur la base du comportement**, ou **le suivi et l'évaluation des performances** des travailleurs.

L'add-in n'y entre pas parce que :
- l'accès est **délégué à la seule boîte de l'utilisateur connecté** (`office-auth.ts`, manifest `Mailbox.ReadWrite.User`) — impossible de superviser la boîte d'un tiers ;
- les sorties (résumés, brouillons, tri) sont des **aides personnelles**, jamais des décisions sur une personne ;
- les règles de triage sont définies par l'utilisateur pour lui-même (`triage-rules.ts`).

**Points de vigilance à documenter dans l'usage prévu (R3) :**
- ne pas utiliser les métriques du tableau de bord (`dashboard.ts` : non lus, « needs reply ») comme indicateur de performance d'un salarié ;
- ne pas dériver de la télémétrie (ADR-006) des tableaux de suivi individuel — les spans portent le nom du modèle et des compteurs, pas d'identité, mais un backend pourrait les croiser avec l'utilisateur authentifié.

**Conclusion : système à risque limité.** Les obligations substantielles sont celles de l'art. 50, plus l'art. 4 pour le déployeur.

### 4.3 Transparence (art. 50)

**Art. 50, § 1 — interaction avec des personnes physiques.** Le fournisseur veille à ce que les personnes soient informées qu'elles interagissent avec un système d'IA, sauf si c'est évident. L'add-in s'appelle « AI Assistant » (renommable via `appName`), se présente comme un chat, affiche un compteur de tokens et des « Sources ». Le caractère IA est évident pour l'utilisateur direct. **Écarts :** aucune mention explicite dans l'interface (aucune chaîne « généré par IA », « peut contenir des erreurs » dans `ChatPanel.tsx`, `EmailInsightBanner.tsx`, `DashboardPanel.tsx`) ; le renommage `appName` peut faire disparaître le mot « AI » du nom. → **R1.**

**Art. 50, § 2 — marquage du contenu synthétique.** Les fournisseurs de systèmes d'IA générant du **texte** veillent à ce que les sorties soient marquées dans un format lisible par machine et détectables comme générées artificiellement, dans la mesure où c'est techniquement possible. Exception : fonction d'assistance à l'édition standard ne modifiant pas substantiellement les données d'entrée. La rédaction de réponses complètes (`draft_new_email`, `reply_to_email`, « Insert into email ») et les résumés dépassent l'édition standard.

État actuel : un brouillon inséré dans Outlook ne porte **aucune marque**, ni visible ni machine-readable. Le texte est ensuite relu, modifié et envoyé par l'utilisateur, ce qui atténue le risque mais ne supprime pas l'obligation du fournisseur « dans la mesure du possible ». → **R2.** Les lignes directrices et le code de bonnes pratiques de la Commission sur le marquage (art. 50, § 7) préciseront le niveau attendu ; en attendre la version finale ne dispense pas d'une mesure raisonnable.

**Art. 50, § 4 — hypertrucages / textes d'intérêt public.** Non concerné.

### 4.4 Modèles à usage général (chap. V)

Portées par le fournisseur du modèle. Le projet contribue à la traçabilité en exposant le nom du modèle (`settings.model`, attribut de span `gen_ai.*`) et en laissant l'organisation choisir un modèle auto-hébergé.

---

## 5. Mesures existantes rapprochées des principes du règlement

Bien que non obligatoires pour un système à risque limité, plusieurs exigences des systèmes à haut risque (art. 9 à 15) sont partiellement satisfaites et constituent un bon socle pour les codes de conduite volontaires (art. 95).

| Principe | Mesure en place | Référence |
|----------|-----------------|-----------|
| Contrôle humain (art. 14) | Aucun email envoyé automatiquement ; suppressions, réponses aux réunions et étiquettes de rétention confirmées hors iframe ; avertissement « rayon d'impact » ≥ 10 éléments ; mode révision par défaut pour le triage | `agent-loop.ts:1236-1312`, `triage.ts:242-295`, `RulesPanel.tsx` |
| Robustesse et cybersécurité (art. 15) | Validation de forme des sorties du modèle, vocabulaire fermé des classifieurs, prompt anti-injection, assainissement Markdown, CSP | audit sécurité § 2 |
| Exactitude / traçabilité | « Sources » calculées de façon déterministe à partir des appels d'outils réels, jamais auto-déclarées par le modèle | `agent-loop.ts:1187-1222`, `Citations.tsx` |
| Gouvernance des données (art. 10) | Porte de classification Purview + heuristique ; rédaction pré-envoi ; auto-analyse désactivée par défaut | ADR-005, `redaction.ts`, `settings.ts` |
| Journalisation (art. 12) | Télémétrie opt-in, attributs structurels uniquement, endpoint choisi par l'organisation | ADR-006 |
| Transparence d'usage | Compteur de tokens par conversation et par jour visible en permanence | `ChatPanel.tsx:1156-1170`, `usage-store.ts` |
| Documentation | Guide utilisateur avec page « Privacy & security », ADR, registre des codes d'erreur | `docs/user-guide/`, `docs/adr/`, `docs/error-codes.md` |
| Signalement | Politique de divulgation coordonnée | `SECURITY.md` |

**Réserves** (détaillées dans l'audit de sécurité) : certaines écritures — invitations de calendrier avec participants, déplacements, création de règles — s'exécutent sans confirmation ; le contrôle humain y repose sur la consigne du prompt. Les corriger renforce à la fois la sécurité et la posture « human oversight ».

---

## 6. Articulation avec le RGPD

L'AI Act s'applique « sans préjudice » du RGPD (art. 2, § 7). Les emails contiennent des données personnelles de tiers ; leur envoi à un fournisseur de modèle est un traitement dont **l'organisation déployante est responsable**. L'add-in fournit les leviers, l'organisation doit les activer et les documenter :

| Exigence RGPD | Levier dans l'add-in | Reste à faire côté déployeur |
|---------------|----------------------|------------------------------|
| Base légale, information des personnes | — | Mettre à jour la politique interne / registre des traitements |
| Sous-traitant (art. 28) | Endpoint configurable, modèle local possible (`DEFAULT_BASE_URL` = Ollama local) | DPA avec le fournisseur de modèle ; vérifier non-entraînement et rétention |
| Minimisation (art. 5) | Rédaction pré-envoi, porte de classification, auto-analyse opt-in | Verrouiller ces réglages via `config.json` (`purviewFilterEnabled`, `locked`) |
| Transferts hors UE (chap. V) | Choix de l'endpoint | Choisir un fournisseur/région UE ou encadrer le transfert |
| AIPD (art. 35) | Documentation technique disponible | Recommandée : traitement à grande échelle de correspondance, usage d'une technologie nouvelle |
| Conservation | Historique local, 50 conversations max, suppression manuelle | Définir une durée ; demander la fonction de purge (R5) |
| Droits des personnes | Données dans la boîte mail de l'utilisateur et son navigateur uniquement | Procédure d'exercice des droits couvrant le `localStorage` du poste |

---

## 7. Écarts et recommandations

| ID | Recommandation | Base | Priorité | Effort |
|----|----------------|------|----------|--------|
| **R1** | Ajouter une mention permanente dans le panneau (« Réponses générées par une IA — vérifiez avant d'agir ») et un libellé « Analyse IA » sur la bannière d'insights et le résumé du tableau de bord. Rendre la mention indépendante du `appName`. | Art. 50 § 1 | P1 | S |
| **R2** | Marquer le texte inséré ou pré-rempli dans un brouillon : (a) pied de page textuel configurable par l'organisation (`config.json`, ex. `aiDisclosureFooter`), activé par défaut ; (b) en-tête Internet machine-readable en mode composition via `item.internetHeaders.setAsync` (jeu de requêtes Mailbox 1.8, dégradation gracieuse en dessous). Documenter le choix dans une ADR. | Art. 50 § 2 | P1 | M |
| **R3** | Publier une **notice de transparence** (`docs/ai-transparency-notice.md`, FR/EN) : usage prévu et usages exclus (§ 4.2), fonctionnement (modèle tiers configurable, outils), données traitées et destinataires, limites connues (hallucinations, injection de prompt, heuristiques approximatives), mesures de contrôle humain, contact. Faire pointer `manifest.json` → `developer.privacyUrl` vers cette notice plutôt que vers la racine du dépôt. | Art. 50, art. 13 (bonne pratique), RGPD art. 13 | P1 | S |
| **R4** | Consigner la qualification de risque dans une ADR (« ADR-007 — Qualification AI Act : système à risque limité ») avec les hypothèses du § 4 et les conditions de réexamen (nouvelle fonctionnalité d'analyse des personnes, boîtes partagées, inférence d'émotions). | Gouvernance, art. 95 | P2 | S |
| **R5** | Fonction « Effacer toutes les données locales » et rétention configurable de l'historique ; corriger la documentation qui présente la porte Purview comme désactivée par défaut. | RGPD art. 5 § 1 e), exactitude de l'information | P2 | S |
| **R6** | Étendre la confirmation humaine aux invitations de calendrier avec participants et aux mutations de règles de triage (constats S1 et S3 de l'audit). | Art. 14 (bonne pratique), art. 50 § 1 cohérence « rien n'est envoyé automatiquement » | P1 | S |
| **R7** | Section « Maîtrise de l'IA » dans le guide utilisateur (limites, vérification des faits, injection de prompt, quand ne pas utiliser l'assistant) que le déployeur peut réutiliser pour l'art. 4. | Art. 4 (déployeur) | P2 | S |
| **R8** | Documenter dans `docs/deployment.md` un « profil conforme » de `config.json` : porte Purview verrouillée activée, redaction verrouillée, télémétrie désactivée ou vers un endpoint UE, `baseUrl` verrouillé vers une passerelle d'entreprise. | Art. 10 / RGPD minimisation | P2 | S |
| **R9** | Interdire explicitement, dans `CLAUDE.md` B6 et la notice, l'ajout d'inférence d'émotions ou de scoring des correspondants. | Art. 5 § 1 f) | P2 | XS |

---

## 8. Matrice de conformité

| Disposition | Applicabilité | État | Référence |
|-------------|---------------|------|-----------|
| Art. 4 — maîtrise de l'IA | Déployeur | Partiel — guide utilisateur existant, pas de section « limites » | R7 |
| Art. 5 — pratiques interdites | Tous | **Conforme** | R9 (garde-fou) |
| Art. 6 / annexe III — haut risque | — | **Non applicable** dans l'usage prévu | R3, R4 |
| Art. 50 § 1 — information d'interaction avec une IA | Fournisseur / déployeur | Partiel — évident de fait, non explicité | R1 |
| Art. 50 § 2 — marquage du texte généré | Fournisseur | **Non conforme** | R2 |
| Art. 50 § 4 — hypertrucages | — | Non applicable | — |
| Art. 53-55 — modèles GPAI | Fournisseur du modèle | Hors périmètre | — |
| Art. 25 — modification substantielle | Déployeur | À documenter | R3 |
| Art. 95 — codes de conduite | Volontaire | Bon socle (§ 5) | R4 |
| RGPD (art. 2 § 7 AI Act) | Déployeur | Leviers présents, documentation à compléter | § 6, R5, R8 |

---

## 9. Conditions de réexamen

Réévaluer cette analyse si :
- une fonctionnalité analyse des **personnes** (ton, sentiment, fiabilité d'un expéditeur, performance d'un collaborateur) ;
- l'add-in accède à des boîtes partagées ou déléguées, ou agrège des métriques sur plusieurs utilisateurs ;
- un envoi d'email ou une réponse à réunion devient automatique ;
- la Commission publie les lignes directrices art. 50 § 7 ou le code de bonnes pratiques sur le marquage ;
- le règlement est amendé (paquet « omnibus numérique » en discussion en 2025-2026 sur le calendrier d'application).
