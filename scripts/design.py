"""Design system Agirc-Arrco et chemins communs."""
from pathlib import Path
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

RACINE = Path(__file__).resolve().parent.parent

VIOLET, LILAS, LILAS_CLAIR = "951B81", "D49FCB", "F6ECF4"
TEXTE, TEXTE_2, FILET = "1A1A1A", "5C5C5C", "E4DFE3"
POLICE = "Space Grotesk"  # repli Calibri géré par Excel si la police est absente

# Statuts : teintes douces (fond, texte)
STATUTS = {
    "OK": ("E3F1E6", "1A1A1A"),
    "Partiel": ("FBF0DA", "1A1A1A"),
    "KO": ("F8E1E1", "1A1A1A"),
    "Non testé": ("EEEAED", "5C5C5C"),
}

COLONNES = ["ID", "Catégorie", "Thème testé", "Prompt à copier", "Jeu de données",
            "Résultat attendu", "Réponse obtenue", "Statut", "Note /5",
            "Date du test", "Commentaire"]
LARGEURS = [16, 10, 28, 60, 22, 50, 60, 12, 9, 14, 50]
CATEGORIES = ["S", "M", "C"]
MAX_COMMENTAIRE = 220


def fond(couleur): return PatternFill("solid", start_color=couleur, end_color=couleur)
def police(**kw): return Font(name=POLICE, color=kw.pop("color", TEXTE), **kw)


FILET_BAS = Border(bottom=Side(style="thin", color=FILET))
_s = Side(style="thin", color=FILET)
BORDURE = Border(left=_s, right=_s, top=_s, bottom=_s)
HAUT_GAUCHE = Alignment(wrap_text=True, vertical="top", horizontal="left")
CENTRE = Alignment(wrap_text=True, vertical="top", horizontal="center")


def chemin(code, *parts):
    return RACINE.joinpath("travail", code, *parts)


def xlsx(code):
    return RACINE / "livrables" / code / f"REC_ARIA_{code}_v1_20261201.xlsx"
