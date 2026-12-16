"""
Tableau de bord Eau - Renault Tanger Melloussa
Pipeline : source unique 'database_Eaux' -> 1 fichier CSV propre par graphe Looker Studio.

Pourquoi ce decoupage :
- Toutes les donnees viennent de la feuille 'database_Eaux'.
- Le BLOC JOURNALIER (lignes de dates, en haut) sert aux repartitions YTD
  (EP/Process, EI/EP, EI/Process) : ce sont des SOMMES de colonnes.
- Le 2eme TABLEAU (mensuel, en-tete 'Mois') sert aux scorecards KPI et aux
  deux graphes du bas (cout EI/EP par mois, ED/EOR par mois).

Robuste aux changements de l'Excel : on ne fixe AUCUN numero de ligne en dur.
On detecte le debut du tableau mensuel (cellule 'Mois' en colonne A) ; le bloc
journalier = toutes les lignes-dates situees AU-DESSUS. Si une colonne se
deplace, il suffit de modifier le dictionnaire COLS ci-dessous (une seule ligne).
Le nom du fichier Excel est resolu automatiquement (le dernier export dans data/).
"""

from pathlib import Path
import parametres as cfg
import datetime
import glob
import os
import warnings
import openpyxl
from openpyxl.utils import column_index_from_string as col_idx

warnings.filterwarnings("ignore")

# ---------------------------------------------------------------------------
# CONFIGURATION  ->  seul endroit a modifier si une colonne change dans l'Excel
# ---------------------------------------------------------------------------
SHEET = "database_Eaux"
OUT_DIR = Path("../outputs/looker_sources")        # dossier de sortie
DATA_DIRS = ["../data", "data", "."]
FILE_GLOBS = ["Synth*Eaux*2026*VF*.xlsm", "Synth*Eaux*2026*VF*.xlsx"]

# Repartitions YTD = SOMME de ces colonnes sur le bloc journalier
COLS = {
    "ep_process": {"Cantines": "L", "Sanitaires": "M", "IFMIA": "N", "Arrosage": "V"},
    "ei_ep":      {"EI_Facturation": "E", "EP_Facturation": "F"},
    "ei_process": {"Peinture": "AA", "TARs": "AE", "STEP": "AF", "AEB": "AG",
                   "TC": "AH", "Bouclier": "AL", "Incendie": "AM",
                   "Autres Process": "AN"},
}

# Colonnes du 2eme tableau (mensuel) utilisees par les graphes du bas / KPI
MONTHLY = {
    "Mois": "A", "KPI_EAU": "B", "TCM": "C",
    "EI_Facturation": "E", "EP_Facturation": "F",
    "ED_Total": "J", "EOR_Total": "K",
    "KPI_Eau_Obj": "AW",            # objectif mensuel (courbe a ajouter au graphe)
}
ORDER_MOIS = ["Janvier", "Fevrier", "Mars", "Avril", "Mai", "Juin", "Juillet",
              "Aout", "Septembre", "Octobre", "Novembre", "Decembre"]


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def resoudre_fichier():
    """Retourne le dernier export Excel present dans data/."""
    candidats = []
    for d in DATA_DIRS:
        for motif in FILE_GLOBS:
            candidats += glob.glob(os.path.join(d, motif))
    candidats = [c for c in candidats if os.path.exists(c)]
    if not candidats:
        raise FileNotFoundError(
            f"Aucun 'Synth*Eaux*2026*VF*.xlsm' trouve dans {DATA_DIRS}.")
    return max(candidats, key=os.path.getmtime)


def load_sheet(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    return wb[SHEET]


def find_monthly_header_row(ws):
    """Ligne de l'en-tete du 2eme tableau (cellule A = 'Mois')."""
    for r in range(1, ws.max_row + 1):
        if str(ws.cell(row=r, column=1).value).strip().lower() == "mois":
            return r
    raise ValueError("En-tete 'Mois' du 2eme tableau introuvable.")


def col(ws, r, letter):
    return ws.cell(row=r, column=col_idx(letter)).value


def num(v):
    return v if isinstance(v, (int, float)) else 0


def write_csv(name, header, rows):
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    path = OUT_DIR / name
    with open(path, "w", encoding="utf-8") as f:
        f.write(",".join(header) + "\n")
        for row in rows:
            f.write(",".join(str(c) for c in row) + "\n")
    print(f"  -> {path}")
    return path


# ---------------------------------------------------------------------------
# 1) Repartitions YTD (bloc journalier : somme de colonnes)
# ---------------------------------------------------------------------------
def ytd_sum(ws, letter, last_daily_row):
    total = 0
    for r in range(2, last_daily_row + 1):
        if isinstance(ws.cell(row=r, column=1).value, datetime.datetime):
            total += num(col(ws, r, letter))
    return total


def build_ytd_breakdowns(ws, last_daily_row):
    print("Repartitions YTD (somme bloc journalier) :")
    for key, mapping in COLS.items():
        rows = [(poste, ytd_sum(ws, letter, last_daily_row))
                for poste, letter in mapping.items()]
        rows.sort(key=lambda x: x[1], reverse=True)          # tri decroissant
        write_csv(f"{key}_ytd.csv", ["Poste", "Volume_m3"], rows)
        for poste, val in rows:
            print(f"     {poste:<16} = {val:>8} m3")


# ---------------------------------------------------------------------------
# 2) Graphes mensuels (2eme tableau)
# ---------------------------------------------------------------------------
def read_monthly(ws, header_row):
    """Lit les lignes mensuelles (jusqu'a la ligne 'YTD-...'), garde les mois remplis."""
    data = []
    r = header_row + 1
    while r <= ws.max_row:
        mois = ws.cell(row=r, column=1).value
        if mois is None:
            r += 1
            continue
        m = str(mois).strip()
        if m.upper().startswith("YTD"):
            break
        kpi = col(ws, r, MONTHLY["KPI_EAU"])
        if isinstance(kpi, (int, float)) and kpi != 0:        # mois reellement saisi
            data.append({
                "Mois": m,
                "KPI_EAU": round(float(kpi), 4),
                "EI_Facturation": num(col(ws, r, MONTHLY["EI_Facturation"])),
                "EP_Facturation": num(col(ws, r, MONTHLY["EP_Facturation"])),
                "ED_Total": num(col(ws, r, MONTHLY["ED_Total"])),
                "EOR_Total": num(col(ws, r, MONTHLY["EOR_Total"])),
                "KPI_Eau_Obj": round(float(num(col(ws, r, MONTHLY["KPI_Eau_Obj"]))), 4),
            })
        r += 1
    return data


def build_monthly_charts(ws, monthly):
    print("Graphes mensuels (2eme tableau) :")
    # Bas-gauche : Cout de consommation EP/EI par mois (+ courbes KPI EAU et objectif)
    write_csv("monthly_cost_ei_ep.csv",
              ["Mois", "EI_Facturation", "EP_Facturation", "KPI_EAU", "KPI_Eau_Obj"],
              [(d["Mois"], d["EI_Facturation"], d["EP_Facturation"],
                d["KPI_EAU"], d["KPI_Eau_Obj"])
               for d in monthly])
    # Bas-droite : ED_Total et EOR_Total par mois
    write_csv("monthly_ed_eor.csv",
              ["Mois", "ED_Total", "EOR_Total"],
              [(d["Mois"], d["ED_Total"], d["EOR_Total"]) for d in monthly])


# ---------------------------------------------------------------------------
# 3) Scorecards KPI (2eme tableau + lignes Synthese J-1 / M-1)
# ---------------------------------------------------------------------------
def build_kpi_scorecards(ws, monthly, header_row):
    # YTD : ligne 'YTD-...'
    ytd_kpi = ytd_tcm = None
    for r in range(header_row, ws.max_row + 1):
        if str(ws.cell(row=r, column=1).value).strip().upper().startswith("YTD"):
            ytd_kpi = round(float(col(ws, r, "B")), 4)
            ytd_tcm = num(col(ws, r, "C"))
            break

    # J-1 : derniere ligne-date du bloc 'J-1 Synthese' (KPI le plus recent)
    kpi_j1 = tcm_j1 = None
    for r in range(ws.max_row, header_row, -1):
        if isinstance(ws.cell(row=r, column=1).value, datetime.datetime):
            k = col(ws, r, "B")
            if k not in (None, 0):
                kpi_j1 = round(float(k), 4)
                tcm_j1 = num(col(ws, r, "C"))
                break

    kpi_mtd = monthly[-1]["KPI_EAU"] if monthly else None      # dernier mois saisi
    objectif = cfg.OBJECTIF

    rows = [
        ("KPI_J1",  kpi_j1,  round(objectif / kpi_j1 * 100, 2) if kpi_j1 else "", objectif),
        ("KPI_MTD", kpi_mtd, round(objectif / kpi_mtd * 100, 2) if kpi_mtd else "", objectif),
        ("KPI_YTD", ytd_kpi, round(objectif / ytd_kpi * 100, 2) if ytd_kpi else "", objectif),
        ("KPI_predit_annee", ytd_kpi, round(objectif / ytd_kpi * 100, 2) if ytd_kpi else "", objectif),
        ("TCM_J1", tcm_j1, "", ""),
        ("TCM_YTD", ytd_tcm, "", ""),
    ]
    print("Scorecards KPI :")
    write_csv("kpi_scorecards.csv", ["KPI", "Valeur", "Pct_objectif", "Objectif"], rows)
    for r in rows:
        print(f"     {r[0]:<18} = {r[1]}")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    source = resoudre_fichier()
    print(f"Source : {source}\n")
    ws = load_sheet(source)
    header_row = find_monthly_header_row(ws)        # debut 2eme tableau
    last_daily_row = header_row - 1                 # fin du bloc journalier
    print(f"Bloc journalier : lignes 2..{last_daily_row} | 2eme tableau a la ligne {header_row}\n")

    build_ytd_breakdowns(ws, last_daily_row)
    print()
    monthly = read_monthly(ws, header_row)
    build_monthly_charts(ws, monthly)
    print()
    build_kpi_scorecards(ws, monthly, header_row)
    print(f"\nTermine. Importez les CSV de '{OUT_DIR}/' comme sources dans Looker Studio.")


if __name__ == "__main__":
    main()
