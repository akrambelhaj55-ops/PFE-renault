"""
================================================================
PFE - Renault Group Tanger Melloussa  -  Systeme intelligent Eau
================================================================
data_loader.py  -  SOURCE DE VERITE UNIQUE pour la lecture Excel.

Pourquoi ce module ?
La feuille 'database_Eaux' contient maintenant TROIS choses melangees :
  1. le BLOC JOURNALIER (lignes de dates, en haut) ;
  2. un 2eme TABLEAU mensuel (en-tete 'Mois', puis Janvier..Decembre, YTD) ;
  3. des blocs de Synthese 'J-1' et 'M-1' (qui REPETENT des dates deja
     presentes dans le bloc journalier -> doublons).

Tous les notebooks lisaient l'Excel chacun de leur cote avec des filtres
differents -> doublons, lignes-mois prises pour des donnees, et plantages
quand une feuille disparait (Synthese_mois, Synthese Eau Industrielle/Potable
ont ete SUPPRIMEES). Ici on lit PROPREMENT une seule fois.

Regle d'or : aucun notebook ne fait plus pd.read_excel('database_Eaux').
Il importe ce module :  import data_loader as dl
"""

import parametres as cfg
import re
import glob
import os
import warnings
import numpy as np
import pandas as pd

warnings.filterwarnings("ignore")

# ─────────────────────────────────────────────
# CONFIGURATION  (seul endroit a toucher si une colonne change)
# ─────────────────────────────────────────────
FEUILLE_DB = "database_Eaux"
FEUILLE_J1 = "data J-1"
TCM_MIN_PROD = cfg.MIN_PROD          # vehicules min. pour un vrai jour de production
SEUIL_OBJECTIF = cfg.OBJECTIF

# Dossiers ou chercher le dernier export Excel (relatifs ET absolus)
DATA_DIRS = ["../data", "data", ".", os.path.join(os.path.dirname(__file__), "..", "data")]
# Motifs de nom acceptes (l'Excel change de nom : (2), (13), espaces/underscores...)
FILE_GLOBS = ["Synth*Eaux*2026*VF*.xlsm", "Synth*Eaux*2026*VF*.xlsx"]

# Colonnes a sommer pour les repartitions YTD (graphes camembert/barres Looker)
YTD_EP_PROCESS = {"Cantines": "EP Cantines", "Sanitaires": "EP Sanitaires",
                  "IFMIA": "EP IFMIA", "Arrosage": "EP Arrosage"}
YTD_EI_EP = {"EI_Facturation": "EI_Facturation", "EP_Facturation": "EP_Facturation"}
YTD_EI_PROCESS = {"Peinture": "EI_Peinture", "TARs": "EI_TARs", "STEP": "EI_STEP",
                  "AEB": "EI_AEB", "TC": "EI_TC", "Bouclier": "EI_Bouclier",
                  "Incendie": "EI_Incendie", "Autres Process": "EI Autres Process"}

# Source UNIQUE (format long/tidy) pour les 3 graphes YTD : EI/EP, EP/Process, EI/Process.
# Une ligne par (jour x poste) -> un seul filtre de periode pilote les 3 graphes Looker.
DETAIL_PROCESS = {
    "EI_EP": {"EI Facturation": "EI_Facturation", "EP Facturation": "EP_Facturation"},
    "EP_Process": {"Sanitaires": "EP Sanitaires", "Cantines": "EP Cantines",
                   "Arrosage": "EP Arrosage", "IFMIA": "EP IFMIA"},
    "EI_Process": {"Peinture": "EI_Peinture", "STEP": "EI_STEP", "TARs": "EI_TARs",
                   "AEB": "EI_AEB", "Incendie": "EI_Incendie", "TC": "EI_TC",
                   "Bouclier": "EI_Bouclier", "Autres Process": "EI Autres Process"}}

# Source UNIQUE (format long) pour les 3 graphes PROCESS PEINTURE :
# camembert EI vs ED (totaux), barres detail EI (gauche), barres detail ED (droite).
DETAIL_PEINTURE = {
    "EI_ED": {"EI Peinture": "EI_Peinture", "ED Peinture": "ED_Peinture"},
    "EI_Detail": {"EI TTS CATA PA": "EI_TTS CATA_PA",
                  "EI Application PA": "EI_Application PA"},
    "ED_Detail": {"ED TTS CATA PA": "ED_TTS CATA_PA",
                  "ED Application PA": "ED_Application PA"}}

# Noms de mois (2eme tableau) -> numero. Sert au graphe 'Cout mensuel' (12 mois).
MOIS_NUM = {"Janvier": 1, "Février": 2, "Fevrier": 2, "Mars": 3, "Avril": 4,
            "Mai": 5, "Juin": 6, "Juillet": 7, "Août": 8, "Aout": 8,
            "Septembre": 9, "Octobre": 10, "Novembre": 11, "Décembre": 12,
            "Decembre": 12}


# ─────────────────────────────────────────────
# 0) RESOLUTION DU FICHIER  (le nom de l'Excel change a chaque export)
# ─────────────────────────────────────────────
def resoudre_fichier(fichier=None):
    """
    Retourne un chemin de fichier Excel valide.
    - Si 'fichier' est fourni et existe -> on le garde.
    - Sinon on cherche le plus recent 'Synth*Eaux*2026*VF*.xlsm' dans data/.
    Evite tout plantage quand le nom change (ex: (2).xlsm -> (13).xlsm).
    """
    if fichier and os.path.exists(fichier):
        return fichier

    candidats = []
    for d in DATA_DIRS:
        for motif in FILE_GLOBS:
            candidats += glob.glob(os.path.join(d, motif))
    candidats = [c for c in candidats if os.path.exists(c)]
    if not candidats:
        raise FileNotFoundError(
            "Aucun fichier 'Synth*Eaux*2026*VF*.xlsm' trouve dans "
            f"{DATA_DIRS}. Place l'export Excel dans data/."
        )
    # le plus recemment modifie
    return max(candidats, key=os.path.getmtime)


# ─────────────────────────────────────────────
# 1) BLOC JOURNALIER  (corrige le bug des doublons)
# ─────────────────────────────────────────────
def lire_journalier(fichier_excel=None):
    """
    Retourne UNIQUEMENT les vraies lignes journalieres, sans doublon.
    - Les lignes-mois (Janvier, YTD...) -> Date devient NaT -> supprimees.
    - Les doublons des blocs Synthese J-1/M-1 -> supprimes (on garde la 1ere
      occurrence, celle du bloc journalier qui vient avant dans la feuille).
    - Les jours futurs vides (TCM = NaN) -> supprimes.
    """
    fichier_excel = resoudre_fichier(fichier_excel)
    df = pd.read_excel(fichier_excel, sheet_name=FEUILLE_DB, header=0)
    df.columns = df.columns.str.strip()
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df = df[df["Date"].notna()]                       # vire lignes-mois / entetes
    df = df[df["TCM"].notna()]                         # vire jours futurs vides
    df = df.drop_duplicates(subset="Date", keep="first")   # vire doublons Synthese
    df = df.sort_values("Date").reset_index(drop=True)
    return df.copy()


# ─────────────────────────────────────────────
# 2) 2eme TABLEAU MENSUEL  (KPI + graphes du bas)
# ─────────────────────────────────────────────
def _trouver_ligne_mois(brut):
    """Index (0-based) de la ligne dont la 1ere cellule == 'Mois'."""
    for i in range(len(brut)):
        if str(brut.iloc[i, 0]).strip().lower() == "mois":
            return i
    raise ValueError("En-tete 'Mois' du 2eme tableau introuvable dans database_Eaux.")


def lire_mensuel(fichier_excel=None):
    """
    Retourne (df_mois, ytd) :
      df_mois = un DataFrame des mois reellement saisis, colonnes :
                Mois, KPI_EAU, TCM, EI_Facturation, EP_Facturation,
                ED_Total, EOR_Total, KPI_Eau_Obj
      ytd     = dict de la ligne 'YTD-2026' (memes cles).
    Lecture par POSITION pour rester aligne sur le bloc journalier
    (A=Mois, B=KPI, C=TCM, E=EI_Fact, F=EP_Fact, J=ED_Total, K=EOR_Total,
     AW=KPI Eau Obj -> objectif mensuel).
    """
    fichier_excel = resoudre_fichier(fichier_excel)
    brut = pd.read_excel(fichier_excel, sheet_name=FEUILLE_DB, header=None)
    h = _trouver_ligne_mois(brut)
    POS = {"Mois": 0, "KPI_EAU": 1, "TCM": 2, "EI_Facturation": 4,
           "EP_Facturation": 5, "ED_Total": 9, "EOR_Total": 10,
           "KPI_Eau_Obj": 48}   # AW = objectif KPI du mois

    mois, ytd = [], None
    for i in range(h + 1, len(brut)):
        label = brut.iloc[i, 0]
        if pd.isna(label):
            continue
        label = str(label).strip()
        rec = {k: _num(brut.iloc[i, p]) for k, p in POS.items() if k != "Mois"}
        rec["Mois"] = label
        if label.upper().startswith("YTD"):
            ytd = rec
            break
        if rec["KPI_EAU"] not in (None, 0) and not np.isnan(rec["KPI_EAU"]):
            mois.append(rec)

    df_mois = pd.DataFrame(mois)[["Mois", "KPI_EAU", "TCM", "EI_Facturation",
                                  "EP_Facturation", "ED_Total", "EOR_Total",
                                  "KPI_Eau_Obj"]]
    return df_mois, ytd


def lire_cout_mensuel(fichier_excel=None, annee=2026):
    """
    Table du graphe 'Cout EP/EI par mois' = LES 12 MOIS.
    L'objectif (KPI Eau Obj, col AW) existe pour les 12 mois ; on le garde partout.
    EI/EP et KPI_EAU sont laisses VIDES (NaN) pour les mois sans donnees reelles,
    pour que la courbe objectif aille jusqu'a decembre alors que barres + KPI reel
    s'arretent au mois courant.
    Colonnes : Date, Mois, EI_Facturation, EP_Facturation, KPI_EAU, KPI_Eau_Obj.
    'lire_mensuel()' reste inchangee -> le calcul des KPI n'est pas affecte.
    """
    fichier_excel = resoudre_fichier(fichier_excel)
    brut = pd.read_excel(fichier_excel, sheet_name=FEUILLE_DB, header=None)
    h = _trouver_ligne_mois(brut)
    POS = {"KPI_EAU": 1, "EI_Facturation": 4, "EP_Facturation": 5, "KPI_Eau_Obj": 48}

    lignes = []
    for i in range(h + 1, len(brut)):
        label = brut.iloc[i, 0]
        if pd.isna(label):
            continue
        label = str(label).strip()
        if label.upper().startswith("YTD"):
            break
        num_mois = MOIS_NUM.get(label)
        if not num_mois:
            continue
        rec = {k: _num(brut.iloc[i, p]) for k, p in POS.items()}
        if np.isnan(rec["KPI_Eau_Obj"]) and np.isnan(rec["KPI_EAU"]):
            continue
        rec["Mois"] = label
        rec["Mois_num"] = num_mois
        rec["Date"] = f"{annee}-{num_mois:02d}-01"
        if np.isnan(rec["KPI_EAU"]):          # mois futur -> objectif seul
            rec["EI_Facturation"] = np.nan
            rec["EP_Facturation"] = np.nan
        lignes.append(rec)

    df = pd.DataFrame(lignes).sort_values("Mois_num").reset_index(drop=True)
    return df[["Date", "Mois", "EI_Facturation", "EP_Facturation",
               "KPI_EAU", "KPI_Eau_Obj"]]


def lire_facturation_journaliere(fichier_excel=None):
    """
    Bloc journalier (1er tableau) reduit aux colonnes de facturation :
        Date | EI_Facturation | EP_Facturation | KPI_EAU   (1 ligne par jour)
    Jours reels, sans doublon. KPI_EAU vide = jour d'arret/sans production
    (laisse NaN -> cellule vide cote Looker, pas de point parasite).
    """
    dj = lire_journalier(fichier_excel)
    sub = dj[["Date", "EI_Facturation", "EP_Facturation", "KPI EAU"]].copy()
    sub = sub.rename(columns={"KPI EAU": "KPI_EAU"})
    sub["Date"] = sub["Date"].apply(lambda d: pd.Timestamp(d).strftime("%Y-%m-%d"))
    return sub.reset_index(drop=True)


# ─────────────────────────────────────────────
# 3) KPI officiels (J-1 / MTD / YTD)  depuis le 2eme tableau
# ─────────────────────────────────────────────
def calculer_kpis(fichier_excel=None):
    """
    KPI calcules a partir des memes chiffres que l'Excel (2eme tableau) :
      kpi_ytd  = ligne YTD-2026
      kpi_mtd  = dernier mois reellement saisi
      kpi_j1   = derniere journee reelle du bloc journalier (colonne 'KPI EAU')
    """
    fichier_excel = resoudre_fichier(fichier_excel)
    dj = lire_journalier(fichier_excel)
    df_mois, ytd = lire_mensuel(fichier_excel)
    derniere = dj.iloc[-1]

    kpi_j1 = _num(derniere.get("KPI EAU"))
    if kpi_j1 in (None, 0) or np.isnan(kpi_j1):
        tcm = _num(derniere.get("TCM"))
        kpi_j1 = _num(derniere.get("E_Appro Facturation")) / tcm if tcm else np.nan

    return {
        "kpi_ytd": round(ytd["KPI_EAU"], 3) if ytd else np.nan,
        "kpi_mtd": round(df_mois.iloc[-1]["KPI_EAU"], 3) if len(df_mois) else np.nan,
        "kpi_j1": round(kpi_j1, 3),
        "date_j1": pd.Timestamp(derniere["Date"]).date(),
        "tcm_j1": _num(derniere.get("TCM")),
        "conso_j1": _num(derniere.get("E_Appro Facturation")),
        "tcm_ytd": ytd["TCM"] if ytd else np.nan,
        "cumul_ytd": ytd["EI_Facturation"] + ytd["EP_Facturation"] if ytd else np.nan,
        "objectif": SEUIL_OBJECTIF,
    }


# ─────────────────────────────────────────────
# 4) Repartitions YTD (somme des colonnes du bloc journalier)
# ─────────────────────────────────────────────
def sommes_ytd(fichier_excel=None, mapping=None):
    """Somme YTD de chaque colonne du mapping {nom_affiche: nom_colonne}."""
    fichier_excel = resoudre_fichier(fichier_excel)
    dj = lire_journalier(fichier_excel)
    res = {}
    for nom, col in (mapping or {}).items():
        if col in dj.columns:
            res[nom] = float(pd.to_numeric(dj[col], errors="coerce").fillna(0).sum())
    return res


# ─────────────────────────────────────────────
# 5) Table LONGUE (tidy) : source UNIQUE des 3 graphes YTD
# ─────────────────────────────────────────────
def construire_detail_long(fichier_excel=None, groupes=None):
    """
    Table LONGUE (tidy) generique pour des graphes Looker depuis UNE source :
        Date | Groupe | Categorie | Volume_m3   (une ligne par jour x poste)
    'groupes' = dict {Groupe: {Categorie: nom_colonne}}.
    Sommer Volume_m3 par Categorie redonne exactement les valeurs YTD.
    Looker : dimension = Categorie, metrique = SUM(Volume_m3),
    filtre du graphe = Groupe, un seul controle de periode (colonne Date).
    """
    fichier_excel = resoudre_fichier(fichier_excel)
    dj = lire_journalier(fichier_excel)
    lignes = []
    for groupe, mapping in (groupes or {}).items():
        for categorie, col in mapping.items():
            if col not in dj.columns:
                continue
            vals = pd.to_numeric(dj[col], errors="coerce").fillna(0)
            for d, v in zip(dj["Date"], vals):
                lignes.append({"Date": pd.Timestamp(d).strftime("%Y-%m-%d"),
                               "Groupe": groupe, "Categorie": categorie,
                               "Volume_m3": round(float(v), 1)})
    return pd.DataFrame(lignes, columns=["Date", "Groupe", "Categorie", "Volume_m3"])


def construire_detail_process(fichier_excel=None):
    """Table longue des 3 graphes YTD globaux (EI_EP / EP_Process / EI_Process)."""
    return construire_detail_long(fichier_excel, DETAIL_PROCESS)


def construire_detail_peinture(fichier_excel=None):
    """Table longue des 3 graphes PROCESS PEINTURE (EI_ED / EI_Detail / ED_Detail)."""
    return construire_detail_long(fichier_excel, DETAIL_PEINTURE)


# ─────────────────────────────────────────────
# Helpers
# ─────────────────────────────────────────────
def _num(v):
    try:
        f = float(v)
        return np.nan if (np.isnan(f) or np.isinf(f)) else f
    except (TypeError, ValueError):
        return np.nan


def nettoyer_nom(col):
    """Normalise un nom de colonne pour Looker (espaces -> _, vire * et &)."""
    col = str(col).strip().replace("*", "").replace("&", "et")
    return re.sub(r"\s+", "_", col)


# ─────────────────────────────────────────────
# Auto-test rapide
# ─────────────────────────────────────────────
if __name__ == "__main__":
    import sys
    f = resoudre_fichier(sys.argv[1] if len(sys.argv) > 1 else None)
    print(f"Fichier         : {f}")
    dj = lire_journalier(f)
    print(f"Bloc journalier : {len(dj)} lignes | doublons = {dj['Date'].duplicated().sum()}"
          f" | {dj['Date'].min().date()} -> {dj['Date'].max().date()}")
    dm, ytd = lire_mensuel(f)
    print(f"2eme tableau    : {len(dm)} mois saisis | YTD KPI = {ytd['KPI_EAU']:.4f}")
    print("KPIs            :", calculer_kpis(f))
    print("EI/EP YTD       :", sommes_ytd(f, YTD_EI_EP))
    print("EP process YTD  :", sommes_ytd(f, YTD_EP_PROCESS))
    print("EI process YTD  :", sommes_ytd(f, YTD_EI_PROCESS))
