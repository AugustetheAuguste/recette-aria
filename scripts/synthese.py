"""Onglet « Synthèse » : formules vers « Grille de test », graphique aux couleurs du design system.

Structure reprise de la Synthèse de l'Excel du créateur de FAQ (verdict, exécution,
résultats par catégorie, indicateurs globaux, graphique), adaptée au nouveau format :
sans G, sans bonus, sans Score /7, sans anomalies ; la Note /5 est le score.
Colonnes de « Grille de test » : B Catégorie, H Statut, I Note /5.
"""
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList

import design as d

G = "'Grille de test'"
N = 1500  # lignes couvertes par les formules


def r(col): return f"{G}!${col}$2:${col}${N}"


def titre(ws, cell, txt):
    ws[cell] = txt
    ws[cell].font = d.police(size=12, bold=True, color=d.VIOLET)


def ligne(ws, row, libelle, formule, fmt=None):
    ws.cell(row, 1, libelle).font = d.police()
    c = ws.cell(row, 2, formule)
    c.font = d.police(bold=True)
    c.alignment = d.CENTRE
    if fmt:
        c.number_format = fmt
    for col in (1, 2):
        ws.cell(row, col).border = d.FILET_BAS


def construire(wb, code):
    ws = wb["Synthèse"] if "Synthèse" in wb.sheetnames else wb.create_sheet("Synthèse", 0)
    ws.sheet_view.showGridLines = False
    ws["A1"] = f"Synthèse de recette ARIA – assistant {code}"
    ws["A1"].font = d.police(size=16, bold=True, color=d.VIOLET)
    ws["A2"] = "Onglet entièrement calculé à partir de « Grille de test » (mise à jour automatique)."
    ws["A2"].font = d.police(size=10, color=d.TEXTE_2)

    titre(ws, "A4", "Verdict")
    ws["A5"] = "Verdict automatique"
    ws["A5"].font = d.police()
    ws["B5"] = (f'=IF(B13=0,"NON ÉVALUÉ",IF(COUNTIF({r("I")},"<=1")>0,"BLOQUANT",'
                f'IF(B8+B9>0,"EN COURS",IF(AND(ISNUMBER(B24),B24<3.5),"À CORRIGER","PRÊT"))))')
    ws.merge_cells("B5:D5")
    ws["B5"].font = d.police(size=12, bold=True, color=d.VIOLET)
    ws["B5"].alignment = d.CENTRE
    for col in range(1, 5):
        ws.cell(5, col).fill = d.fond(d.LILAS_CLAIR)
    ws["A6"] = ("BLOQUANT : au moins une note ≤ 1 ; EN COURS : cas non testés ou sans statut ; "
                "À CORRIGER : note moyenne < 3,5 ; PRÊT sinon.")
    ws["A6"].font = d.police(size=9, color=d.TEXTE_2)

    titre(ws, "A7", "Exécution")
    st, cat, nt = r("H"), r("B"), r("I")
    ligne(ws, 8, "Cas « Non testé »", f'=COUNTIF({st},"Non testé")')
    ligne(ws, 9, "Cas sans statut (à juger)", f"=B13-COUNTA({st})")
    ligne(ws, 10, "Cas « OK »", f'=COUNTIF({st},"OK")')
    ligne(ws, 11, "Cas « Partiel »", f'=COUNTIF({st},"Partiel")')
    ligne(ws, 12, "Cas « KO »", f'=COUNTIF({st},"KO")')
    ligne(ws, 13, "Total de lignes de test", f"=COUNTA({cat})")
    ligne(ws, 14, "Taux d'exécution", "=IF(B13=0,0,(B13-B8-B9)/B13)", "0%")

    titre(ws, "A16", "Résultats par catégorie")
    for i, t in enumerate(["Catégorie", "Lignes", "Exécutées", "Réussies (OK)",
                           "Taux de réussite", "Note moyenne /5"]):
        c = ws.cell(17, 1 + i, t)
        c.font = d.police(bold=True, color="FFFFFF")
        c.fill = d.fond(d.VIOLET)
        c.alignment = d.CENTRE if i else d.HAUT_GAUCHE
    for row, (k, lib) in zip((18, 19, 20), [("S", "S – Simples"), ("M", "M – Moyens"), ("C", "C – Complexes")]):
        ws.cell(row, 1, lib)
        ws.cell(row, 2, f'=COUNTIF({cat},"{k}")')
        ws.cell(row, 3, f'=B{row}-COUNTIFS({cat},"{k}",{st},"Non testé")-COUNTIFS({cat},"{k}",{st},"")')
        ws.cell(row, 4, f'=COUNTIFS({cat},"{k}",{st},"OK")')
        ws.cell(row, 5, f'=IF(C{row}=0,"",D{row}/C{row})').number_format = "0%"
        ws.cell(row, 6, f'=IFERROR(AVERAGEIFS({nt},{cat},"{k}"),"")').number_format = "0.00"
        for col in range(1, 7):
            c = ws.cell(row, col)
            c.font = d.police()
            c.border = d.FILET_BAS
            c.alignment = d.CENTRE if col > 1 else d.HAUT_GAUCHE

    titre(ws, "A22", "Indicateurs globaux")
    ligne(ws, 24, "Note moyenne /5 (toutes catégories)", f'=IFERROR(AVERAGE({nt}),"")', "0.00")
    ligne(ws, 25, "Taux de réussite global", '=IF(SUM(C18:C20)=0,"",SUM(D18:D20)/SUM(C18:C20))', "0%")
    ligne(ws, 26, "Cas avec une note ≤ 1", f'=COUNTIF({nt},"<=1")')

    # Graphique : note moyenne par catégorie
    ch = BarChart()
    ch.type = "col"
    ch.title = "Note moyenne /5 par catégorie"
    ch.add_data(Reference(ws, min_col=6, min_row=18, max_row=20), titles_from_data=False)
    ch.set_categories(Reference(ws, min_col=1, min_row=18, max_row=20))
    ch.legend = None
    ch.y_axis.scaling.min, ch.y_axis.scaling.max = 0, 5
    ch.y_axis.delete = ch.x_axis.delete = False
    s = ch.series[0]
    s.graphicalProperties.solidFill = d.VIOLET
    s.graphicalProperties.line.solidFill = d.VIOLET
    s.dLbls = DataLabelList()
    s.dLbls.showVal = True
    for a in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
        setattr(s.dLbls, a, False)
    ch.height, ch.width = 7.5, 14
    ws.add_chart(ch, "A28")

    ws.column_dimensions["A"].width = 38
    for col in "BCDEF":
        ws.column_dimensions[col].width = 18
    return ws
