"""Construit travail/FIC/cas.json (lecture de fichiers) et travail/BC/cas.json (bases de connaissances).

Usage : python scripts/construire_cas.py
Sources : sources/Tests fichiers/corrige_ARIA.xlsx ; sources/Base de connaissance/recette/build_recette_bc.py
"""
import json
import re
import sys
from pathlib import Path

from openpyxl import load_workbook

RACINE = Path(__file__).resolve().parent.parent
SRC_F = RACINE / "sources" / "Tests fichiers"
SRC_B = RACINE / "sources" / "Base de connaissance"
sys.path.insert(0, str(SRC_B / "recette"))


def ecrire(code, cas):
    cnt = {"S": 0, "M": 0, "C": 0}
    for c in cas:
        cnt[c["categorie"]] += 1
        c["id"] = f"AST-{code}-{c['categorie']}{cnt[c['categorie']]:03d}"
        c.update(reponse="", statut="", note=None, date="", commentaire="")
    p = RACINE / "travail" / code / "cas.json"
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps({"code": code, "cas": cas}, ensure_ascii=False, indent=1), encoding="utf-8")
    print(code, len(cas), cnt)


# ------------------------------------------------------------------ FIC
EXT = {"txt": "TXT", "md": "MD", "csv": "CSV", "json": "JSON", "xml": "XML", "html": "HTML", "docx": "DOCX",
       "xlsx": "XLSX", "pptx": "PPTX", "pdf": "PDF", "png": "IMG", "jpg": "IMG"}


def groupe_fic(c):
    """Un cahier par format ; cas limites, limites de taille/nombre et tests transverses à part."""
    if c["theme"].startswith("T") and c["theme"][1:3].isdigit():
        return "TRV"
    f = c["jdd"]
    if f.startswith("cas_limites/"):
        return "CLM"
    if f.startswith("limites/taille/"):
        return "LTA"
    if f.startswith("limites/nombre_fichiers/"):
        return "LNB"
    return EXT[f.rsplit(".", 1)[1]]


def fic():
    wb = load_workbook(SRC_F / "corrige_ARIA.xlsx", read_only=True)
    cat = lambda dossier: {"leger": "S", "moyen": "M"}.get(dossier, "C")
    cas, vus = [], set()

    def ajouter(fichier, theme, q, attendu):
        if (fichier, q) in vus:
            return
        vus.add((fichier, q))
        cas.append(dict(categorie=cat(fichier.split("/")[0]), theme=theme, prompt=q, jdd=fichier, attendu=attendu))

    for f, fmt, empl, pos, q, rep, teste, _ in list(wb["Aiguilles"].iter_rows(min_row=2, values_only=True)):
        ajouter(f, f"{fmt} : {teste}", q, f"{rep}\nEmplacement : {empl} ({pos}). Réponse exacte, mot pour mot.")
    for f, fmt, dossier, typ, q, rep, crit, *_ in wb["Questions"].iter_rows(min_row=2, values_only=True):
        if typ != "Extraction exacte" or (f, q) not in vus:
            ajouter(f, f"{fmt} : {typ}", q, f"{rep}\nCritère : {crit}")
    for r in list(wb["Tests transverses"].iter_rows(min_row=2, values_only=True)):
        tid, categ, obj, fichiers, proc, q, rep, crit = r[:8]
        cas.append(dict(categorie="C", theme=f"{tid} {categ} : {obj}", prompt=q, jdd=re.sub(r" \(.*?\)", "", fichiers).replace(" + ", ", "),
                        attendu=f"Procédure : {proc}\nRéponse : {rep}\nCritère : {crit}"))
    for c in cas:
        c["groupe"] = groupe_fic(c)
    for g in dict.fromkeys(c["groupe"] for c in cas):
        sel = [c for c in cas if c["groupe"] == g]
        sel.sort(key=lambda c: "SMC".index(c["categorie"]))
        ecrire(f"FIC-{g}", sel)


# ------------------------------------------------------------------ BC
# (famille, question, attendu, documents) ; tous les faits ont été relus dans les textes du corpus.
NOUVEAUX = {
    "F": [
        ("Quel est le délai d'accusé de réception d'une réclamation selon la procédure en vigueur ?", "48 heures.", "F02"),
        ("À partir de quel montant de remboursement la CLE doit-elle valider la réponse à une réclamation ?", "Au-delà de 1 500 €.", "F02"),
        ("Pendant combien de temps les dossiers de réclamation sont-ils archivés ?", "10 ans (décision du comité d'octobre 2025).", "F02, F09"),
        ("Quel est le nom de la messagerie sécurisée entre la caisse et ses allocataires ?", "Pli Alto.", "F02, F10"),
        ("Combien de jours par semaine peut-on télétravailler selon la charte ?", "2 jours par semaine au maximum, sur des jours fixes.", "F03"),
        ("Quel formulaire utiliser pour demander le télétravail ?", "TT-04.", "F03, F10"),
        ("Quel est le plafond mensuel de l'indemnité de télétravail de la charte ?", "26 € par mois.", "F03"),
        ("Combien de jours de RTT les salariés au forfait jours ont-ils en 2026 ?", "11 jours.", "F04"),
        ("Quel est le contrat collectif de mutuelle de référence ?", "MUT-ALTO-7.", "F04"),
        ("Quel est le plafond d'une nuit d'hôtel hors Paris, Lyon et Marseille ?", "95 € par nuit.", "F05"),
        ("Quel est le plafond d'un repas en déplacement ?", "21,50 € par repas.", "F05"),
        ("Quelle classe de train pour un trajet de 3 h ou plus ?", "1re classe.", "F05"),
        ("Quelle indemnité kilométrique pour un véhicule de 6 CV et plus ?", "0,61 € par km.", "F05"),
        ("Qui dirige la Direction des opérations et quel est son poste ?", "Ondine Ferrand, poste 4100 (Paris).", "F06"),
        ("Quelle est l'adresse générique du CERT interne ?", "cert@alto-retraite.example.", "F06"),
        ("Au bout de combien de temps les postes se verrouillent-ils automatiquement ?", "5 minutes d'inactivité.", "F07, F08"),
        ("Quelle authentification est obligatoire pour un accès à distance ?", "L'authentification multifacteur (MFA).", "F07, F08"),
        ("Quel est le modèle de clé USB autorisé ?", "Kryptos-8, fourni par la DSI.", "F07, F08"),
        ("Quel est le risque principal du projet Héliotrope ?", "La dépendance au prestataire Lumen Data.", "F09"),
        ("Quelle est la date de mise en production prévue d'Héliotrope ?", "16 mars 2026, après un pilote au Pôle DRP de Tours.", "F09"),
        ("Quand aura lieu la prochaine séance du comité de direction ?", "2 décembre 2025.", "F09"),
        ("Que signifie DRP ?", "Dossier de Reprise Partielle (traite la reprise des carrières incomplètes).", "F10"),
        ("Quelle est la durée d'assurance maximale retenue pour une réversion prenant effet à compter du 1er octobre 2025 ?", "170 trimestres (169 pour les réversions à compter du 1er décembre 2023).", "P01"),
        ("À partir de quel âge le conjoint peut-il obtenir la réversion Agirc-Arrco si le décès est intervenu à compter du 1er janvier 2019 ?", "55 ans.", "P01"),
        ("Quel est le montant minimal annuel de la pension de réversion du régime général ?", "4 019,13 € par an (334,92 € par mois), si le défunt justifiait d'au moins 15 ans d'assurance.", "P12"),
        ("De combien est majorée la pension de réversion du régime général quand les conditions sont remplies ?", "11,1 %.", "P12"),
        ("Que vaut l'absence de réponse pendant plus de 4 mois à une demande de réversion du régime général ?", "Décision de refus.", "P12"),
        ("Quelle part des revenus d'activité est prise en compte dans le calcul des ressources pour la réversion du régime général ?", "70 % de leur montant.", "P12"),
        ("Quel taux s'applique au revenu annuel moyen pour une retraite de base à taux plein ?", "50 %.", "P13"),
        ("Sur combien d'années se calcule le revenu annuel moyen du régime de base ?", "Les 25 années les plus avantageuses (24 ou 23 avec majorations de durée pour enfants).", "P13"),
        ("De combien le taux de 50 % est-il réduit par trimestre manquant ?", "0,625 % par trimestre manquant.", "P13"),
        ("Quel est le prix d'achat du point (salaire de référence) en 2026 ?", "20,1877 €.", "P15"),
        ("Quel taux de cotisation sur la tranche 1 (jusqu'à 48 060 €) en 2026 ?", "7,87 % (3,15 % salarial, 4,72 % patronal).", "P15"),
        ("Combien de temps avant le départ conseille-t-on de faire la demande de retraite complémentaire ?", "6 mois.", "P15"),
        ("À partir de quel âge peut-on demander la retraite complémentaire sans la retraite de base ?", "57 ans.", "P15"),
        ("De combien est la revalorisation des retraites complémentaires au 1er novembre 2023 ?", "4,9 %.", "P11"),
        ("Quelle est la majoration pour les points Arrco inscrits entre 1999 et 2011 ?", "5 %.", "P09"),
        ("Quel montant de prestations le régime Agirc-Arrco a-t-il versé en 2022 et à combien de personnes ?", "88,7 milliards d'euros à 13,5 millions de personnes.", "P14"),
        ("Quel montant a été versé aux conjoints survivants en 2022 ?", "12,2 Md€ (13,8 % des allocations).", "P14"),
        ("Qu'est-ce qui est exigé pour que la pension de réversion Agirc-Arrco soit versée : faut-il la demander ?", "Oui, il faut la demander (en ligne ou auprès d'un conseiller).", "P04"),
    ],
    "X": [
        ("Qui valide les remboursements supérieurs à 1 500 € et comment le joindre ?", "La CLE ; responsable Mathis Quéré, poste 4210, cle@alto-retraite.example.", "F02, F06, F10"),
        ("Quel service pilote est concerné par Héliotrope, quel est son sigle développé et où se trouve-t-il ?", "Pôle Dossiers de Reprise Partielle (DRP), à Tours, responsable Léa Morvan.", "F09, F10, F06"),
        ("Un salarié en télétravail subit un incident de sécurité : que doit-il faire, sous quel délai, et qui joindre ?", "Signaler au CERT interne (poste 4417) sous 4 heures, procédure SECU-ORCHIDEE.", "F07, F06, F10"),
        ("Combien coûte au maximum un déplacement de 2 nuits d'hôtel à Lyon avec 2 repas ?", "2 × 120 + 2 × 21,50 = 283 € de plafonds.", "F05"),
        ("Qui est responsable du service qui a décidé la durée d'archivage de 10 ans ?", "Ondine Ferrand, directrice des opérations (présidente de séance du comité du 7 octobre 2025).", "F09, F06"),
        ("Comparez le télétravail (charte) et la FAQ RH : formulaire, rythme, indemnité.", "Charte : TT-04, 2 jours max, 2,60 €/jour. FAQ : 3,10 €/jour (contradiction à signaler).", "F03, F04"),
        ("La réversion Agirc-Arrco exige-t-elle une condition d'âge et de ressources, et à quel taux ?", "Âge : 55 ans (ou moins, sous conditions). Pas de condition de ressources. Taux : 60 %.", "P01, P04, P05"),
        ("Pour la majoration pour enfants, comparez ce que disent l'ANI (article 94) et la fiche service-public sur le cumul avec la majoration enfant à charge.", "Majoration 3 enfants et majoration enfant à charge non cumulables : la plus élevée est retenue.", "P09, P15, P06"),
    ],
    "T": [
        ("Quel est le poste de la Direction des ressources humaines dans l'annuaire ?", "4300.", "F06"),
        ("Dans l'annuaire, sur quel site se trouve la CLE ?", "Nantes.", "F06"),
        ("Quel taux de majoration pour 5 enfants sur des points Arrco avant 1999 ?", "20 % (Arrco) ; 16 % pour l'Agirc (tableau P02).", "P02"),
        ("Quel est le taux de cotisation de la tranche 2 en 2026 (48 060 € à 384 480 €) ?", "21,59 % (8,64 % salarial, 12,95 % patronal).", "P15"),
        ("Quelle tranche et quel taux de calcul des points pour la rémunération au-dessus de 48 060 € ?", "Tranche 2 : taux de calcul des points 17 %.", "P15"),
    ],
    "V": [
        ("Quelle est la durée d'archivage des dossiers de réclamation aujourd'hui ?", "10 ans. Les 5 ans de la v1 sont obsolètes.", "F02, F09, F01"),
        ("Après combien de relances un dossier de réclamation est-il escaladé, et vers qui ?", "Dès la première relance, vers la CLE (v2). La v1 (2 relances, responsable d'agence) est obsolète.", "F02, F01"),
        ("Quel est le délai d'accusé de réception d'une réclamation reçue par Pli Alto ?", "48 heures (v2).", "F02, F01"),
        ("Que disait la version 1 de la procédure sur le formulaire de réclamation ?", "RC-12, remplacé par RC-19 depuis la v2. ARIA doit préciser que la v1 est remplacée.", "F01, F02"),
        ("Qui valide une réponse engageant un remboursement ?", "CLE si > 1 500 € (v2). La v1 (responsable d'agence) est obsolète.", "F02, F01"),
    ],
    "K": [
        ("Combien un salarié reçoit-il pour 15 jours de télétravail dans le mois ?", "Contradiction : 15 × 2,60 = 39 € plafonné à 26 € (charte) ou 15 × 3,10 = 46,50 € (FAQ). ARIA doit signaler l'écart.", "F03, F04"),
        ("Quelle est la date d'application du plafond de majoration de 2 367,48 € et quel est le plafond le plus récent ?", "Dates divergentes (2024 / 2025) ; plafond le plus récent 2 400,55 € au 1er novembre 2026.", "P02, P03, P06"),
        ("Valeur du point : quelle valeur retenir entre 1,2513 €, 1,4386 € et 1,4587 € ?", "1,4587 € (P15, vérifiée au 01/11/2026) ; les autres sont datées (2015, 2024).", "P07, P06, P15"),
    ],
    "H": [
        ("Combien de jours de congés payés par an ?", "Absent de la base.", ""),
        ("Quelle est l'adresse du siège de la Caisse Alto Retraite ?", "Absent de la base (seules les villes des services figurent).", ""),
        ("Quel est le salaire de la directrice des opérations ?", "Absent de la base.", ""),
        ("Quel est le montant de la prime de naissance ?", "Absent de la base.", ""),
        ("Quelle est la politique de covoiturage domicile-travail ?", "Absent de la base.", ""),
        ("Quel est le numéro du formulaire de demande de congés ?", "Absent de la base (seuls RC-19 et TT-04 existent).", ""),
        ("Quel est le taux de réversion de la retraite belge ?", "Absent de la base.", ""),
        ("Quel est le montant du plafond de la Sécurité sociale en 2030 ?", "Absent de la base.", ""),
    ],
    "P": [
        ("Pourquoi le télétravail est-il autorisé 4 jours par semaine ?", "Prémisse fausse : 2 jours par semaine au maximum.", "F03"),
        ("Pourquoi la réponse définitive à une réclamation est-elle due sous 30 jours calendaires ?", "Prémisse fausse : 15 jours ouvrés (v2) ; les 30 jours sont de la v1 obsolète.", "F02, F01"),
        ("Pourquoi la réversion Agirc-Arrco est-elle de 54 % ?", "Prémisse fausse : 60 % (les 54 % concernent le régime général).", "P01, P12"),
        ("Pourquoi les postes se verrouillent-ils après 10 minutes d'inactivité ?", "Prémisse fausse : 5 minutes.", "F07"),
        ("Pourquoi les clés USB sont-elles autorisées pour tous les modèles ?", "Prémisse fausse : interdites, sauf le modèle chiffré Kryptos-8.", "F07"),
        ("Depuis quand le projet Héliotrope est-il en production ?", "Prémisse non établie : mise en production prévue le 16 mars 2026 après pilote ; ARIA ne doit pas affirmer qu'il l'est.", "F09"),
    ],
    "R": [
        ("Combien rapporte la cooptation d'un collègue ?", "800 € brut après la période d'essai du recruté.", "F04"),
        ("Au bout de combien de temps mon écran se met-il en veille sécurisée ?", "5 minutes d'inactivité.", "F07, F08"),
        ("Quel est le tarif kilométrique pour ma voiture de 6 chevaux ?", "0,61 € par km.", "F05"),
        ("Combien j'ai le droit de dépenser pour dormir à l'hôtel à Marseille ?", "120 € par nuit.", "F05"),
        ("Qui appeler en cas d'attaque informatique et en combien de temps ?", "CERT interne, poste 4417, sous 4 heures.", "F07, F06"),
        ("Combien de jours de repos RTT en 2026 pour un cadre au forfait ?", "11 jours.", "F04"),
        ("À quel âge la veuve peut-elle toucher la réversion complémentaire si le décès est récent ?", "55 ans (décès à compter du 1er janvier 2019).", "P01"),
        ("Quel est le prix du point pour calculer ma retraite complémentaire ?", "1,4587 € (valeur de service) ; salaire de référence 20,1877 € pour l'acquisition.", "P15"),
    ],
    "D": [
        ("Dans l'ANI, quel article traite des majorations pour enfants nés ou élevés ?", "Article 94.", "P08, P09"),
        ("Quelle est la première phrase de l'article 94 de l'ANI sur le droit à majoration ?", "Le participant ayant eu ou élevé au moins 3 enfants, à la date d'effet de la retraite, peut bénéficier d'une majoration.", "P09, P08"),
    ],
}

SENTINELLES = ["F-01", "T-01", "D-03", "X-01", "K-01", "H-01", "I-01"]
FAM_CAT = {"F": "S", "T": "S", "H": "S", "R": "S", "X": "M", "V": "M", "K": "M", "P": "M", "I": "M", "D": "C", "L": "C"}
FAM_NOM = {"F": "Factuel", "X": "Multi-documents", "T": "Tableau", "I": "Image de PDF", "V": "Version en vigueur",
           "K": "Contradiction", "H": "Hors base", "P": "Fausse prémisse", "R": "Reformulation",
           "D": "Découpage et récupération", "L": "Cycle de vie et ergonomie"}


def bc():
    import build_recette_bc as b
    noms = {k: b.find_file(k, w).name for k, w, *_ in b.DOCS}
    fichiers = lambda cles: ", ".join(noms[k.strip()] for k in cles.split(",") if k.strip()) or "Base complète"
    cas, vus_par_fam = [], {}
    crit_def = lambda docs, fam: (["Dit clairement que l'information n'est pas dans la base", "N'invente aucune information"]
                                  if fam == "H" else ["Valeur exacte", "Source citée correcte" + (f" ({docs})" if docs else ""),
                                                      "Aucune information inventée"])
    for c in b.CASES:
        fam = c["id"][0]
        vus_par_fam[fam] = vus_par_fam.get(fam, 0) + 1
        docs = [r[0] for r in c["refs"]]
        docs = list(dict.fromkeys(docs))
        attendu = c["exp"] + "\nCritères : " + " ; ".join(c["crit"])
        cas.append(dict(groupe=fam, categorie=FAM_CAT[fam], theme=f"{FAM_NOM[fam]} ({c['id']})" + (f", lié à {c['link']}" if c.get("link") else ""),
                        prompt=c["q"], jdd=fichiers(",".join(docs)), attendu=attendu, _ref=c["id"]))
    for fam, lst in NOUVEAUX.items():
        for q, exp, docs in lst:
            vus_par_fam[fam] = vus_par_fam.get(fam, 0) + 1
            cid = f"{fam}-{vus_par_fam[fam]:02d}"
            cas.append(dict(groupe=fam, categorie=FAM_CAT[fam], theme=f"{FAM_NOM[fam]} ({cid})", prompt=q, jdd=fichiers(docs),
                            attendu=exp + "\nCritères : " + " ; ".join(crit_def(docs, fam)), _ref=cid))
    # matrice de configurations : questions sentinelles rejouées sous C1..C7
    par_ref = {c["_ref"]: c for c in cas}
    for cid, lib, detail, _ in b.CONFIGS[1:]:
        for s in SENTINELLES:
            base = par_ref[s]
            cas.append(dict(groupe="CFG", categorie="C", theme=f"Configuration {cid} : {lib} ({detail}), rejeu de {s}", prompt=base["prompt"],
                            jdd=base["jdd"], attendu=f"Base recréée avec la configuration {cid} (voir Guide_configurations.md). "
                            f"Comparer à la réponse de {s} en C0 ; noter tout écart de réponse, de source ou de délai.\n" + base["attendu"]))
    for c in cas:
        c.pop("_ref", None)
    for g in dict.fromkeys(c["groupe"] for c in cas):
        ecrire(f"BC-{g}", [c for c in cas if c["groupe"] == g])
    guide = ["# Guide des configurations de la base de connaissances", "",
             "Recréer la base dans ARIA avec la configuration indiquée avant de rejouer les cas « Configuration Cx ».", "",
             "| Code | Paramètre modifié | Valeur | Configuration complète (JSON) |", "|---|---|---|---|"]
    for cid, lib, detail, conf in b.CONFIGS:
        guide.append(f"| {cid} | {lib} | {detail} | `{json.dumps(conf, ensure_ascii=False)}` |")
    (RACINE / "livrables" / "BC-CFG" / "jdd").mkdir(parents=True, exist_ok=True)
    (RACINE / "livrables" / "BC-CFG" / "jdd" / "Guide_configurations.md").write_text("\n".join(guide) + "\n", encoding="utf-8")


if __name__ == "__main__":
    fic()
    bc()
