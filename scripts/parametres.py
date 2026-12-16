"""Seuils locaux. Les valeurs par défaut sont fictives et réservées aux essais."""
import json
from pathlib import Path

chemin = Path(__file__).resolve().parents[1] / "config" / "parametres.json"
options = json.loads(chemin.read_text(encoding="utf-8")) if chemin.exists() else {}
OBJECTIF = float(options.get("objectif", 2.0))
MIN_PROD = int(options.get("minimum_production", 10))
MARGE = float(options.get("facteur_alerte", 1.2))
MIN_RECYCLAGE = float(options.get("minimum_recyclage", 0.05))
SEUILS = options.get("seuils", {})
if OBJECTIF <= 0 or MIN_PROD < 1 or MARGE < 1:
    raise ValueError("Paramètres de production ou d’alerte invalides")
