"""
================================================================
PFE - Renault Group Tanger Melloussa  -  Systeme intelligent Eau
================================================================
nettoyage_rapport_322.py  -  Application du paragraphe 3.2.2 du rapport.

Trois etapes de nettoyage / normalisation appliquees au dataset :
  Etape 1 : valeurs nulles (0) des colonnes de consommation -> NaN.
  Etape 2 : filtre de production (TCM >= cfg.MIN_PROD) -> retire weekends / arrets.
  Etape 3 : variable categorielle 'type_journee'
            (production_normale / journee_particuliere / lundi_reprise).

Entree : ../outputs/dataset_eau_propre.csv
Sortie : ../outputs/dataset_eau_propre_v2.csv

Script REPRODUCTIBLE et pilote par les donnees : les effectifs affiches
dependent du dataset courant.
"""

import parametres as cfg
import os
import numpy as np
import pandas as pd

# ─────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────
FICHIER_ENTREE = "../outputs/dataset_eau_propre.csv"
FICHIER_SORTIE = "../outputs/dataset_eau_propre_v2.csv"

TCM_MIN = cfg.MIN_PROD                 # seuil de production (vehicules/jour)
CONSO_COLS = ["EI_Facturation", "EP_Facturation", "ED_Total", "EOR_Total"]

# True  -> une journee atypique reste 'journee_particuliere' meme si c'est un lundi.
# False -> la priorite va a 'lundi_reprise'.
ANOMALIE_PRIORITAIRE = True


def _resoudre_entree(chemin):
    for c in [chemin, "outputs/dataset_eau_propre.csv", "dataset_eau_propre.csv"]:
        if os.path.exists(c):
            return c
    raise FileNotFoundError(f"Introuvable : {chemin}. Lance d'abord le pipeline ETL.")


# ─────────────────────────────────────────────
# ETAPE 1 : valeurs nulles -> NaN
# ─────────────────────────────────────────────
def etape1_valeurs_nulles(df):
    print("\n[Etape 1] Valeurs nulles (0 -> NaN) sur les colonnes de consommation")
    for col in CONSO_COLS:
        if col in df.columns:
            nb = int((df[col] == 0).sum())
            df[col] = df[col].replace(0, np.nan)
            etat = f"{nb} zero(s) -> NaN" if nb else "0 (deja propre)"
            print(f"  {col:<16}: {etat}")
        else:
            print(f"  {col:<16}: colonne absente (ignoree)")
    return df


# ─────────────────────────────────────────────
# ─────────────────────────────────────────────
def etape2_filtre_production(df):
    avant = len(df)
    n_tcm0 = int((df["TCM"] == 0).sum())
    n_petit = int(((df["TCM"] > 0) & (df["TCM"] < TCM_MIN)).sum())
    df = df[df["TCM"] >= TCM_MIN].copy().reset_index(drop=True)
    print("\n[Etape 2] Filtre de production (TCM >= %d)" % TCM_MIN)
    print(f"  Avant filtre           : {avant}")
    print(f"  TCM = 0 (supprimees)   : {n_tcm0}")
    print(f"  0 < TCM < {TCM_MIN} (suppr.) : {n_petit}")
    print(f"  Apres filtre           : {len(df)}")
    return df


# ─────────────────────────────────────────────
# ETAPE 3 : classification des journees
# ─────────────────────────────────────────────
def etape3_type_journee(df):
    print("\n[Etape 3] Classification 'type_journee'"
          f" (ANOMALIE_PRIORITAIRE = {ANOMALIE_PRIORITAIRE})")

    atypique = pd.Series(False, index=df.index)
    for col in ["anomalie_kpi", "anomalie_recyclage"]:
        if col in df.columns:
            atypique = atypique | (df[col] == 1)

    if "is_lundi" in df.columns:
        lundi = df["is_lundi"] == 1
    else:
        lundi = df["Date"].dt.dayofweek == 0

    if ANOMALIE_PRIORITAIRE:
        # journee_particuliere prioritaire sur lundi_reprise
        type_j = np.where(atypique, "journee_particuliere",
                          np.where(lundi, "lundi_reprise", "production_normale"))
    else:
        # lundi_reprise prioritaire
        type_j = np.where(lundi, "lundi_reprise",
                          np.where(atypique, "journee_particuliere", "production_normale"))

    df["type_journee"] = type_j
    for t, n in df["type_journee"].value_counts().items():
        print(f"  {t:<22}: {n}")
    return df


# ─────────────────────────────────────────────
# POINT D'ENTREE
# ─────────────────────────────────────────────
def run():
    src = _resoudre_entree(FICHIER_ENTREE)
    df = pd.read_csv(src, parse_dates=["Date"])
    print("=" * 60)
    print(" Nettoyage 3.2.2 -  Renault Tanger")
    print(f" Entree : {src}  ({len(df)} lignes, {len(df.columns)} colonnes)")
    print(f" Periode: {df['Date'].min().date()} -> {df['Date'].max().date()}")
    print("=" * 60)

    df = etape1_valeurs_nulles(df)
    df = etape2_filtre_production(df)
    df = etape3_type_journee(df)

    dossier = os.path.dirname(FICHIER_SORTIE)
    if dossier:
        os.makedirs(dossier, exist_ok=True)
    df.to_csv(FICHIER_SORTIE, index=False)
    print("\n" + "=" * 60)
    print(f" Sortie : {FICHIER_SORTIE}  ({len(df)} lignes, {len(df.columns)} colonnes)")
    print("=" * 60)
    return df


if __name__ == "__main__":
    run()
