# Suivi de la consommation d’eau à Renault Tanger

**Projet de fin d’études de licence en Analytique des Données · FST Tanger · Avril à juin 2026**

Réalisé au sein du département Environnement de la Maintenance Centrale de Renault Tanger Exploitation, à Melloussa, ce projet étudie la consommation d’eau du site dans le cadre du suivi STEP-ZLD.

L’indicateur central est le **volume d’eau consommé par véhicule produit**. Le projet automatise la préparation des relevés Excel, compare des méthodes de détection d’anomalies et évalue la possibilité d’anticiper les dépassements de l’objectif de consommation.

## Du relevé Excel au tableau de bord

Deux scripts exploitent la feuille `database_Eaux` du classeur de synthèse.

- [Le pipeline ETL](scripts/pipeline_etl_eau_renault_1.py) utilise [le module de lecture](scripts/data_loader.py) pour produire `outputs/dataset_eau_propre.csv`. Il calcule le KPI journalier en divisant `E_Appro Facturation` par `TCM`, le nombre de véhicules produits. Le calcul est limité aux journées qui atteignent le minimum de production configuré afin d’éviter les ratios peu représentatifs lors des arrêts.
- [Le script Looker Studio](scripts/build_looker_sources.py) prépare six fichiers CSV dans `outputs/looker_sources/`. Ils alimentent les indicateurs de synthèse, trois graphiques de répartition cumulée depuis janvier et deux graphiques mensuels sur les coûts et les volumes.

Pour les colonnes `ED_Total`, `EOR_Total`, `EI_Facturation` et `EP_Facturation`, le pipeline traite les zéros comme des mesures manquantes et les remplace par la moyenne des valeurs disponibles. Cette règle ne s’applique pas au nombre de véhicules produits.

## Résultats expérimentaux

Les scores résument les essais réalisés pendant le stage. Les mesures, les seuils industriels et les événements de validation restent privés. Les paramètres de démonstration ne permettent donc pas de reproduire ces chiffres.

### Détection d’anomalies

[La comparaison des détecteurs](notebooks/02b_Anomalies_Comparaison.ipynb) évalue les alertes à partir des événements validés sur le terrain. L’échantillon de référence est réduit, ce qui limite la portée des résultats.

| Méthode | Précision | Rappel | F1 |
|---|---:|---:|---:|
| Z-score ≥ 2 | 0,17 | 0,50 | 0,25 |
| Isolation Forest (100 arbres, contamination de 2 %) | 0,33 | 0,50 | 0,40 |

### Prévision du KPI et du dépassement de l’objectif

[La comparaison des modèles prédictifs](notebooks/03b_Prediction_Comparaison.ipynb) utilise une validation croisée temporelle en cinq plis. Les variables décrivent le calendrier, le volume de production et les valeurs passées du KPI. Pour une prévision en amont, le volume de production du jour doit être connu ou estimé.

| Tâche | Résultat de XGBoost | Comparaison |
|---|---:|---|
| Estimer le KPI journalier | MAPE de 18,8 % | 20,1 % pour Random Forest et 51,3 % pour la régression linéaire |
| Prévoir un dépassement de l’objectif | F1 de 0,75 | F1 de 0,67 pour Random Forest |

La MAPE mesure l’erreur absolue moyenne en pourcentage. Le score F1 combine la précision et le rappel.

## Exécution locale

Les classeurs Excel internes et le fichier de validation terrain sont exclus du dépôt. Leur accès est nécessaire pour reproduire l’ensemble des analyses. Utiliser uniquement des données autorisées et vérifier les fichiers générés avant tout partage.

Depuis la racine du projet, avec Python 3 sous macOS ou Linux, créer un environnement dédié.

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install pandas numpy openpyxl
```

Placer le classeur de synthèse dans `data/` sous un nom correspondant à `Synth*Eaux*2026*VF*.xlsm`. Pour comparer les résultats sur une période précise, conserver une seule version du classeur dans ce dossier.

Les seuils par défaut de [parametres.py](scripts/parametres.py) sont fictifs. Pour les adapter, créer localement `config/parametres.json` avec les clés numériques `objectif`, `minimum_production`, `facteur_alerte` et `minimum_recyclage`. Pour l’analyse par seuils du notebook 02, ajouter un objet `seuils` associant les noms des colonnes à leurs limites.

Les commandes suivantes régénèrent les CSV et remplacent les exports du même nom. Les chemins relatifs supposent une exécution depuis `scripts/`.

```bash
cd scripts
python pipeline_etl_eau_renault_1.py
python build_looker_sources.py
python nettoyage_rapport_322.py  # variante filtrée, facultative
cd ..
```

Pour explorer les analyses, installer les dépendances complémentaires puis lancer Jupyter.

```bash
python -m pip install jupyterlab matplotlib scipy scikit-learn xgboost prophet shap joblib
jupyter lab
```

- [01_ETL](notebooks/01_ETL.ipynb) détaille les étapes de préparation. Le script ETL suffit pour générer le CSV.
- [02_Anomalies](notebooks/02_Anomalies.ipynb) explore les consommations atypiques. Pour évaluer les détecteurs dans le notebook 02b, ajouter `data/validation_terrain.csv`.
- [03_ML_Prophet](notebooks/03_ML_Prophet.ipynb) entraîne et sauvegarde les modèles XGBoost et Prophet. [04 — SHAP](notebooks/04_SHAP.ipynb) explique les prédictions du modèle XGBoost sauvegardé par ce notebook. Le notebook 03b mène une comparaison distincte.

### Rapports et alertes

[Le notebook d’alertes](notebooks/05_Alertes.ipynb) prépare un rapport HTML, met à jour Google Sheets et contient des cellules d’envoi par Gmail SMTP. Les transferts sont désactivés par défaut.

- **Google Sheets** — Installer `gspread` et `google-auth`, placer le fichier du compte de service dans `config/credentials.json` et définir la variable d’environnement `PFE_SHEET_ID`. Activer `PFE_EXPORT_SHEETS=1` uniquement pour un classeur autorisé. Les cellules effacent puis réécrivent les onglets.
- **Gmail** — Définir `PFE_SMTP_USER`, `PFE_SMTP_PASSWORD` et `PFE_RECIPIENTS` (adresses séparées par des virgules) dans l’environnement. Vérifier le rapport et les destinataires avant d’activer `PFE_SEND_EMAIL=1` et d’appeler la fonction d’envoi.

### Confidentialité

Les données sources, exports, rapports, modèles entraînés et fichiers de configuration restent locaux. Pour activer le contrôle des fichiers avant chaque commit sur une nouvelle copie, exécuter `git config --local core.hooksPath .githooks`. Effacer les sorties des notebooks et relire le code avant de publier.

## Perspectives

- Enrichir la validation terrain et répéter les comparaisons sur une période plus longue.
- Évaluer BigQuery pour les agrégations du tableau de bord et n8n pour la planification des alertes.

## Équipe et encadrement

- **Réalisation** — Akram Belhaj et Nisrine Moubariki, FST Tanger
- **Encadrement académique** — Pr. Khalid Jebari Hassani, FST Tanger
- **Encadrement industriel** — M. Said Chakdoufi, Renault Tanger Exploitation
