"""
================================================================
PFE - Renault Group Tanger Melloussa
Systeme intelligent de gestion de l'eau
================================================================
Etape 1 : Pipeline ETL - Extraction, Nettoyage, Transformation
Fichier  : pipeline_etl_eau_renault_1.py
================================================================

CHANGEMENTS (suite a la nouvelle structure de l'Excel) :
- L'extraction passe par data_loader.lire_journalier() : plus de doublons
  (les blocs Synthese J-1/M-1 ne polluent plus le dataset), plus de lignes-mois.
- FICHIER_EXCEL resolu automatiquement (le dernier 'Synth*Eaux*2026*VF*.xlsm'
  present dans data/) -> plus de plantage si le nom change (ex: (13).xlsm).
- conso_MA7 calcule une seule fois (il y avait deux affectations contradictoires,
  dont une sur une colonne 'E. Appro Looker' qui faisait planter).
- Chargement en ECRASEMENT complet : fini le mode incremental fragile.
- Memes colonnes de sortie qu'avant -> les notebooks 02..05 restent compatibles.
"""

import parametres as cfg
import os
from datetime import datetime
import numpy as np
import pandas as pd
import warnings

import data_loader as dl   # SOURCE DE VERITE UNIQUE

warnings.filterwarnings("ignore")

# ─────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────
# None => data_loader cherche tout seul le dernier export dans data/.
# On peut aussi forcer un chemin precis, ex :
FICHIER_EXCEL  = None
FICHIER_SORTIE = "../outputs/dataset_eau_propre.csv"
SEUIL_OBJECTIF = dl.SEUIL_OBJECTIF
TCM_MIN_PROD   = dl.TCM_MIN_PROD


# ─────────────────────────────────────────────
# ETAPE 1 : EXTRACTION  (via le loader -> propre par construction)
# ─────────────────────────────────────────────
def extraire_donnees(fichier=None):
    fichier = dl.resoudre_fichier(fichier)
    print(f"[ETL] Lecture (loader) : {fichier}")
    df = dl.lire_journalier(fichier)
    print(f"[ETL] {len(df)} jours reels "
          f"({df['Date'].min().date()} -> {df['Date'].max().date()}) | "
          f"doublons = {df['Date'].duplicated().sum()}")
    return df


# ─────────────────────────────────────────────
# ETAPE 2 : NETTOYAGE
# ─────────────────────────────────────────────
def nettoyer_donnees(df):
    print("[ETL] Nettoyage...")
    df["is_arret"]   = (df["TCM"] < TCM_MIN_PROD).astype(int)
    df["is_weekend"] = (df["Date"].dt.dayofweek >= 5).astype(int)
    df["is_lundi"]   = (df["Date"].dt.dayofweek == 0).astype(int)

    # Un 0 sur une conso = donnee manquante, pas une vraie valeur nulle.
    # -> on remplace le 0 par NaN, PUIS on impute par la MOYENNE de la colonne
    #    (calculee sur les valeurs valides). On ne laisse plus de trou : ainsi
    for col in ["ED_Total", "EOR_Total", "EI_Facturation", "EP_Facturation"]:
        if col in df.columns:
            nb = (df[col] == 0).sum()
            if nb:
                df[col] = df[col].replace(0, np.nan)
                moyenne = df[col].mean()        # moyenne sur les valeurs valides
                df[col] = df[col].fillna(moyenne)
                print(f"  -> {col} : {nb} valeur(s) manquante(s) -> imputee(s) "
                      f"par la moyenne ({moyenne:.1f})")
    return df


# ─────────────────────────────────────────────
# ETAPE 3 : TRANSFORMATION (Feature Engineering)
# ─────────────────────────────────────────────
def transformer_donnees(df):
    print("[ETL] Features...")
    df = df.sort_values("Date").reset_index(drop=True)

    # Temporelles
    df["jour_semaine"]  = df["Date"].dt.dayofweek
    df["mois"]          = df["Date"].dt.month
    df["trimestre"]     = df["Date"].dt.quarter
    df["nom_jour"]      = df["Date"].dt.day_name()
    df["semaine_annee"] = df["Date"].dt.isocalendar().week.astype(int)

    # KPI principal : m3 / vehicule (uniquement vrais jours de production)
    df["KPI_m3_veh"] = np.where(
        df["TCM"] >= TCM_MIN_PROD,
        df["E_Appro Facturation"] / df["TCM"].replace(0, np.nan),
        np.nan,
    )
    df["ratio_EOR_ED"] = df["EOR_Total"] / df["ED_Total"].replace(0, np.nan)
    df["taux_EP"]      = df["EP_Facturation"] / df["E_Appro Facturation"].replace(0, np.nan)
    df["taux_EI"]      = df["EI_Facturation"] / df["E_Appro Facturation"].replace(0, np.nan)

    # Anomalies (regles metier)
    df["anomalie_kpi"] = np.where(
        (df["TCM"] >= TCM_MIN_PROD) & (df["KPI_m3_veh"] > SEUIL_OBJECTIF * cfg.MARGE), 1, 0)
    df["anomalie_recyclage"] = np.where(df["ratio_EOR_ED"] < cfg.MIN_RECYCLAGE, 1, 0)

    # Statistiques mobiles (contexte ML) - conso_MA7 calcule UNE SEULE FOIS
    df["KPI_MA7"]   = df["KPI_m3_veh"].rolling(7,  min_periods=3).mean()
    df["KPI_MA30"]  = df["KPI_m3_veh"].rolling(30, min_periods=7).mean()
    df["conso_MA7"] = df["E_Appro Facturation"].rolling(7, min_periods=3).mean()

    print(f"  -> {len(df.columns)} colonnes")
    print(f"  -> jours production : {(df['TCM'] >= TCM_MIN_PROD).sum()}")
    print(f"  -> jours arret      : {(df['is_arret'] == 1).sum()}")
    print(f"  -> anomalies KPI    : {int(df['anomalie_kpi'].sum())}")
    print(f"  -> anomalies recycl.: {int(df['anomalie_recyclage'].sum())}")
    return df


# ─────────────────────────────────────────────
# ETAPE 4 : CHARGEMENT  (ecrasement complet : plus de mode incremental fragile)
# ─────────────────────────────────────────────
def charger_donnees(df):
    print("[ETL] Sauvegarde...")
    if df.empty:
        print("[ETL] Rien a sauvegarder.")
        return
    dossier = os.path.dirname(FICHIER_SORTIE)
    if dossier:
        os.makedirs(dossier, exist_ok=True)
    df.to_csv(FICHIER_SORTIE, index=False)
    print(f"[ETL] {FICHIER_SORTIE} ({len(df)} lignes, {len(df.columns)} colonnes)")


# ─────────────────────────────────────────────
# POINT D'ENTREE
# ─────────────────────────────────────────────
def run_pipeline():
    print("=" * 55)
    print(" Pipeline ETL Eau - Renault Tanger")
    print(f" Execution : {datetime.now():%Y-%m-%d %H:%M:%S}")
    print("=" * 55)

    df = extraire_donnees(FICHIER_EXCEL)
    if df.empty:
        print("[ETL] Aucune donnee. Fin.")
        return df

    df = nettoyer_donnees(df)
    df = transformer_donnees(df)
    charger_donnees(df)

    print("=" * 55)
    print(" Pipeline termine avec succes")
    print("=" * 55)
    return df


if __name__ == "__main__":
    df_final = run_pipeline()
