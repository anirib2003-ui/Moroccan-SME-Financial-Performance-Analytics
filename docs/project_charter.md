# Charte du Projet (Project Charter)

**Projet :** `Moroccan-SME-Financial-Performance-Analytics`  
**Version :** 1.0  
**Auteur / Lead Analytics :** Anir Ibariken (`github.com/anirib2003-ui`)  
**Référentiel métier :** Plan Comptable Général Marocain (CGNC — Loi n° 9-88) & Loi de Finances 2023  
**Périmètre :** 10 PME marocaines fictives (`SME001` à `SME010`) — Exercices `2023`, `2024`, `2025` (30 observations société-année) — Devise : `MAD`

---

## 1. Contexte et problématique métier

Les PME marocaines représentent le cœur du tissu économique national, mais leur pilotage financier reste souvent limité à une lecture statique et cloisonnée des états de synthèse annuels (`Bilan`, `CPC`, `ESG`). L'absence de consolidation multi-exercices et de suivi croisé entre **rentabilité**, **structure bilancielle** et **trésorerie** masque fréquemment des risques critiques : croissance consommatrice de cash (`effet ciseau BFR`), dérapage des délais clients (`DSO`), dépendance à l'endettement court terme (`5541`) ou bascule vers la **Cotisation minimale (`6705`)**.

Ce projet conçoit un pipeline décisionnel complet (*end-to-end*), 100 % local, permettant de simuler, auditer, stocker et analyser la performance financière de 10 PME marocaines réparties sur 3 secteurs (`Commerce`, `Industrie`, `Services`).

---

## 2. Objectifs du projet

1. **Modélisation comptable rigoureuse (CGNC) :** produire un jeu de données synthétique déterministe et causal au niveau des comptes de base (*leaf accounts*), sans aucun sous-total pré-agrégé.
2. **Qualité et auditabilité (Zéro écart) :** garantir la cohérence inter-états (`Bilan Actif`, `Bilan Passif`, `CPC`, `ESG`, `Flux de trésorerie`) et fiscale (`IS LF 2023`, `CM`, `TVA encaissements`) via **11 règles de contrôle automatisées (`VAL01` à `VAL11`)**.
3. **Architecture SQL & BI professionnelle :** charger les données validées dans **SQL Server Express** (`.\SQLEXPRESS`), exposer des vues analytiques optimisées et concevoir un tableau de bord interactif dans **Power BI Desktop**.
4. **Aide à la décision :** permettre la détection rapide des PME saines, en croissance sous tension, en redressement ou en risque de liquidité, avec comparaison intra-sectorielle sur `2023–2025`.

---

## 3. Périmètre et exclusions

| Inclus (In-Scope) | Exclu (Out-of-Scope) |
|---|---|
| 10 PME fictives (`4 Commerce`, `3 Industrie`, `3 Services`) | Données financières réelles confidentielles de sociétés tierces |
| Exercices `2023`, `2024`, `2025` (clôture au `31/12`, devise `MAD`) | Bilan d'ouverture `2022` (donc `ROA`/`ROE` = `NULL` en `2023`) |
| Bilan Actif/Passif, CPC (44 comptes HT), ESG (TFR + CAF), Flux annexes | Retraitements extra-comptables complexes (IFRS, consolidation groupe) |
| IS progressif pédagogique (LF 2023), CM (`6705`), TVA `20 %` encaissements | Liasses fiscales multi-taux TVA (`7 %`, `10 %`, `14 %`) |
| Exécution 100 % locale (VS Code, Python, SQL Server, Power BI) | Déploiement cloud (BigQuery, AWS, Azure, Google Antigravity) |

---

## 4. Architecture technique et environnement local

| Couche | Outil / Version | Rôle |
|---|---|---|
| **IDE & Workspace** | Visual Studio Code | Organisation (`OneDrive\Bureau\Moroccan-SME-Financial-Performance-Analytics`) |
| **Génération & Audit** | Python `3.13.15` (`.venv`), `pandas 3.1.2`, `numpy 2.5.5`, `openpyxl 3.1.5` | Génération déterministe, validation `VAL01`–`VAL11`, export Excel |
| **Stockage & ETL SQL** | SQL Server Express (`.\SQLEXPRESS`), SSMS, `sqlalchemy 2.1.10`, `pyodbc 5.5.0` | Base dédiée `Moroccan_SME_Performance_DB` *(séparée des autres bases locales)* |
| **Analyse** | T-SQL (vues analytiques, ratios, classement risque) | Calculs KPI reproductibles et contrôles post-chargement |
| **Visualisation** | Power BI Desktop (Power Query, DAX) | Rapport exécutif, diagnostic BFR/TN, benchmark sectoriel |
| **Versioning & Docs** | Git, GitHub (`anirib2003-ui`), Markdown | Traçabilité complète et présentation portfolio |

---

## 5. Gouvernance des dossiers et flux de données

- `data/raw/` : 6 fichiers CSV générés par `python/data_generation/generate_sme_datasets.py`.
- `data/processed/` : jeux de données contrôlés et rapport d'audit Excel (`PASS`/`FAIL` sur `VAL01`–`VAL11`).
- `data/final/` : tables définitives prêtes pour l'ingestion dans `Moroccan_SME_Performance_DB` et Power BI.
- `docs/` : charte, BRD, dictionnaire de données, spécification KPI et modèle comptable CGNC.
- `sql/` : scripts organisés par cycle (`database/`, `tables/`, `views/`, `analysis/`).
- `powerbi/` & `reports/` : fichier `.pbix`, captures d'écran et synthèses analytiques.

---

## 6. Feuille de route (Phases)

| Phase | Contenu principal | Livrables clés | Statut |
|---|---|---|---|
| **Phase 01** | Cadrage, BRD, dictionnaire, KPI & modèle CGNC | 5 documents dans `docs/` | **Validée** |
| **Phase 02** | Génération déterministe Python & audit fiscal/comptable | 6 CSV `data/raw/` + rapport Excel `PASS` | Suivante |
| **Phase 03** | Nettoyage, contrôle qualité indépendant & gel `data/final/` | Scripts `python/data_cleaning/` & `validation/` | Planifiée |
| **Phase 04** | Schéma SQL Server, chargement `pyodbc` & vues KPI | Base `Moroccan_SME_Performance_DB` + scripts `sql/` | Planifiée |
| **Phase 05** | Dashboard Power BI interactif (DAX) & storytelling | Rapport `.pbix` + captures + insights | Planifiée |
| **Phase 06** | Documentation finale (`README.md`) & publication GitHub | Dépôt portfolio complet | Planifiée |

---

## 7. Critères de succès

1. **100 % des contrôles `VAL01` à `VAL11` au statut `PASS`** sur les 30 observations PME-exercice (tolérance `0,01 MAD` comptable, `0,05 MAD` TVA).
2. **Reproductibilité totale :** une ré-exécution du script Python génère exactement les mêmes fichiers CSV et les mêmes résultats d'audit.
3. **Intégrité SQL Server :** clés primaires et étrangères actives, zéro doublon, rapprochement `CSV = SQL = Power BI` au centime près.
4. **Pertinence analytique :** au moins 4 profils économiques clairement lisibles (*Benchmark sain*, *Croissance sous tension BFR*, *Expansion par dette*, *Redressement / difficulté*).

---

## 8. Hypothèses et risques maîtrisés

- **Nature synthétique des données :** aucune donnée personnelle ou confidentielle ; tous les montants sont simulés selon une logique causale documentée (à signaler explicitement dans le `README.md`).
- **Simplification fiscale pédagogique :** `Résultat Fiscal = RAI`, barème progressif LF 2023 appliqué par tranches avec suivi des reports déficitaires (`SME004`, `SME010`), taux de TVA uniforme `20 %`.
- **Synchronisation OneDrive :** le répertoire `.venv/` est exclu via `.gitignore` pour éviter toute pollution Git ; en cas de ralentissement de synchronisation OneDrive, le projet pourra être déplacé hors de `OneDrive\Bureau`.