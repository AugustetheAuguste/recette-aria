"""Génère livrables/<CODE>/REC_ARIA_<CODE>_v2.xlsx depuis travail/<CODE>/cas.json.

Usage : python scripts/produire_excel.py <CODE>

cas.json (source de vérité, jamais à modifier dans l'Excel à la main) :
{
  "code": "EXC",
  "source": "sources/....xlsx", "feuille": "Grille de test",   # pour le contrôle des prompts
  "col_id": 0, "col_prompt": 3,                                  # index de colonne (base 0) dans la source
  "cas": [{"id": "AST-EXC-S01", "id_source": "...", "categorie": "S", "theme": "...",
           "prompt": "...", "jdd": "JDD-EXC-01_nom.md" | "—", "attendu": "...",
           "reponse": "...", "statut": "", "note": null, "date": "JJ/MM/AAAA",
           "commentaire": "...", "note_humaine": null}]
}
"""
import json
import sys
from datetime import datetime

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

import design as d
import synthese


def charger(code):
    return json.loads(d.chemin(code, "cas.json").read_text(encoding="utf-8"))


def produire(code):
    data = charger(code)
    wb = Workbook()
    wb.active.title = "Grille de test"
    ws = wb.active
    ws.append(d.COLONNES)
    for c in data["cas"]:
        date = c.get("date")
        if date:
            date = datetime.strptime(date, "%d/%m/%Y")
        ws.append([c["id"], c["categorie"], c["theme"], c["prompt"], c.get("jdd") or "—",
                   c["attendu"], c.get("reponse") or None, c.get("statut") or None,
                   c.get("note"), date or None, c.get("commentaire") or None])
    n = ws.max_row
    for col in range(1, len(d.COLONNES) + 1):
        h = ws.cell(1, col)
        h.font = d.police(bold=True, color="FFFFFF")
        h.fill = d.fond(d.VIOLET)
        h.alignment = d.CENTRE
        ws.column_dimensions[L(col)].width = d.LARGEURS[col - 1]
        for r in range(2, n + 1):
            c = ws.cell(r, col)
            c.font = d.police()
            c.border = d.BORDURE
            c.alignment = d.CENTRE if col in (1, 2, 8, 9, 10) else d.HAUT_GAUCHE
            if col >= 7:
                c.fill = d.fond(d.LILAS_CLAIR)
            if col == 10:
                c.number_format = "DD/MM/YYYY"
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:{L(len(d.COLONNES))}{n}"

    rng_s, rng_n = f"H2:H{max(n, 1500)}", f"I2:I{max(n, 1500)}"
    dv_s = DataValidation(type="list", formula1='"OK,Partiel,KO,Non testé"', allow_blank=True)
    dv_n = DataValidation(type="list", formula1='"0,1,2,3,4,5"', allow_blank=True)
    ws.add_data_validation(dv_s); ws.add_data_validation(dv_n)
    dv_s.add(rng_s); dv_n.add(rng_n)
    for statut, (bg, fg) in d.STATUTS.items():
        ws.conditional_formatting.add(
            rng_s, CellIsRule(operator="equal", formula=[f'"{statut}"'], fill=d.fond(bg),
                              font=d.police(color=fg)))

    synthese.construire(wb, code)
    wb.move_sheet("Synthèse", offset=-wb.index(wb["Synthèse"]))
    wb.calculation.fullCalcOnLoad = True
    sortie = d.xlsx(code)
    sortie.parent.mkdir(parents=True, exist_ok=True)
    (sortie.parent / "jdd").mkdir(exist_ok=True)
    wb.save(sortie)
    print(sortie, f"{n - 1} cas")


if __name__ == "__main__":
    produire(sys.argv[1])
