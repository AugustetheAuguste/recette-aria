"""Pour chaque cahier (travail/<CODE>/cas.json) : un zip Excel et un zip JDD dans livrables/_envoi/.
Les chemins de la colonne « Jeu de données » sont relatifs au dossier jdd/ du zip JDD.
Usage : python scripts/zipper_livrables.py [CODE ...]   (sans argument : tous)
"""
import json
import re
import sys
import zipfile
from pathlib import Path

import design as d

S = d.RACINE / "sources"
KIT, BC = S / "Tests fichiers", S / "Base de connaissance"
SORTIE = d.RACINE / "livrables" / "_envoi"
NOMS = {
    "TXT": "Fichiers-TXT", "MD": "Fichiers-Markdown", "CSV": "Fichiers-CSV", "JSON": "Fichiers-JSON",
    "XML": "Fichiers-XML", "HTML": "Fichiers-HTML", "DOCX": "Fichiers-Word", "XLSX": "Fichiers-Excel",
    "PPTX": "Fichiers-PowerPoint", "PDF": "Fichiers-PDF", "IMG": "Fichiers-images", "CLM": "Cas-limites",
    "LTA": "Limite-de-taille", "LNB": "Limite-de-nombre-de-fichiers", "TRV": "Tests-transverses",
    "F": "BC-factuel", "X": "BC-multi-documents", "T": "BC-tableaux", "I": "BC-images-de-PDF",
    "V": "BC-version-en-vigueur", "K": "BC-contradictions", "H": "BC-hors-base", "P": "BC-fausses-premisses",
    "R": "BC-reformulations", "D": "BC-decoupage-et-recuperation", "L": "BC-cycle-de-vie-et-ergonomie",
    "CFG": "BC-configurations",
}


def corpus():
    return {p.name: p for sub in ("corpus_public", "corpus_fictif") for p in (BC / sub).iterdir() if p.is_file()}


def fichiers_fic(jdd):
    """jdd = liste de références du kit : chemins, jokers (*), ou « fiche_01.txt à fiche_50.txt »."""
    out = {}
    for tok in (t.strip() for t in jdd.replace(";", ",").split(",")):
        if not tok or tok == "—":
            continue
        if " à " in tok:
            a, b = tok.split(" à ")
            base = KIT / "limites" / "nombre_fichiers"
            n1, n2 = (int(re.search(r'fiche_(\d+)', t).group(1)) for t in (a, b))
            tok_list = [base / f"fiche_{i:02d}.txt" for i in range(n1, n2 + 1)]
        elif "*" in tok:
            tok_list = [p for p in KIT.glob(tok) if p.is_file()]
        else:
            tok_list = [KIT / tok]
        for p in tok_list:
            if not p.exists():
                sys.exit(f"JDD introuvable : {p}")
            out[p.relative_to(KIT).as_posix()] = p
    return out


def zipper(code):
    cas = json.loads((d.RACINE / "travail" / code / "cas.json").read_text(encoding="utf-8"))["cas"]
    groupe = code.split("-", 1)[1]
    x = d.xlsx(code)
    base = f"REC_ARIA_{code}_{NOMS[groupe]}_v1_20261201"
    jdd = {}
    if code.startswith("FIC"):
        for c in cas:
            jdd.update(fichiers_fic(c["jdd"]))
    else:
        c0 = corpus()
        for c in cas:
            noms = list(c0) if c["jdd"] == "Base complète" else [n.strip() for n in c["jdd"].split(", ")]
            for n in noms:
                jdd[n] = c0[n]
        guide = d.RACINE / "livrables" / "BC-CFG" / "jdd" / "Guide_configurations.md"
        if groupe == "CFG":
            jdd["Guide_configurations.md"] = guide
    SORTIE.mkdir(exist_ok=True)
    with zipfile.ZipFile(SORTIE / f"{base}_Excel.zip", "w", zipfile.ZIP_DEFLATED) as z:
        z.write(x, f"{base}.xlsx")
    with zipfile.ZipFile(SORTIE / f"{base}_JDD.zip", "w", zipfile.ZIP_DEFLATED) as z:
        for arc, p in sorted(jdd.items()):
            z.write(p, f"{base}_JDD/{arc}")
    print(f"{code:8} {len(cas):3} cas, {len(jdd):3} JDD")


if __name__ == "__main__":
    codes = sys.argv[1:] or sorted(p.name for p in (d.RACINE / "travail").iterdir() if (p / "cas.json").exists())
    for c in codes:
        zipper(c)
