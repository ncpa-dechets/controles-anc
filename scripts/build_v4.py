"""Construit le modèle V4 du suivi des contrôles ANC à partir du fichier V3.
Usage : python -I build_v4.py <fichier_v3.xlsx> <parcelles.json.gz> <sortie.xlsx>
"""
import sys, gzip, json, re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter

SRC, CADASTRE, OUT = sys.argv[1:4]

INSEE, COMMUNE, PREFIXE, EPCI = "14550", "RUMESNIL", "000", "200065563"
N_INST = 1500     # lignes préparées dans Installations
N_CTRL = 5000     # lignes préparées dans Contrôles
N_COMM = 60       # lignes préparées dans Communes / Tableau de bord

# ---------- styles ----------
FONT = "Arial"
f_norm = Font(name=FONT, size=10)
f_bold = Font(name=FONT, size=10, bold=True)
f_head = Font(name=FONT, size=10, bold=True, color="FFFFFF")
f_title = Font(name=FONT, size=14, bold=True, color="1F4E78")
f_sub = Font(name=FONT, size=11, bold=True, color="1F4E78")
f_note = Font(name=FONT, size=9, italic=True, color="595959")
fill_in_head = PatternFill("solid", fgColor="1F4E78")    # en-tête colonne à saisir
fill_calc_head = PatternFill("solid", fgColor="7F7F7F")  # en-tête colonne calculée
fill_in = PatternFill("solid", fgColor="FFF9E5")         # cellule à saisir
fill_calc = PatternFill("solid", fgColor="F2F2F2")       # cellule calculée
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
wrap_top = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
DATE_FMT = "dd/mm/yyyy"

# ---------- lecture V3 ----------
ws3 = openpyxl.load_workbook(SRC).worksheets[0]
rows = []
for r in range(4, ws3.max_row + 1):
    v = lambda c: ws3.cell(r, c).value
    rows.append(dict(row=r, voie=v(3), num=v(4), parcelle=v(5), adr_sec=v(6), proprio=v(7) or "",
                     prog=v(8), fait=v(9), conf=v(10), raison=v(11)))

# installation à cheval sur 2 parcelles (cellules H45:L46 fusionnées en V3)
merged_pairs = {}
for mr in ws3.merged_cells.ranges:
    if mr.min_col == 8 and mr.max_row > mr.min_row:
        merged_pairs[mr.min_row] = list(range(mr.min_row + 1, mr.max_row + 1))
absorbed = {x for v in merged_pairs.values() for x in v}

# voies alignées sur la Base Adresse Nationale
VOIE_BAN = {
    "Chemin de Druval": "Route de Druval",
    "Route de Druvel": "Route de Druval",
    "Chemin du Clos Pepin": "Chemin du Clos Pépin",
    "Chemin du Lavoir": "Chemin de Lavoir",
    "Impasse du lieu Daune": "Impasse du Lieu Daune",
    "Impasse de la cour du Four": "Impasse de la Cour du Four",
    "Route de Saint Gilles de Livet": "Route de Saint-Gilles de Livet",
    "Route de Saint Gillles de Livet": "Route de Saint-Gilles de Livet",
}

def categorie(p):
    u = p.upper()
    if "COMMUNE" in u:
        return "Commune"
    if re.search(r"\bETAT\b", u):
        return "État / établissement public"
    if re.match(r"\s*(M|MME|MLLE)\s", u):
        return "Particulier"
    return "Personne morale (société, SCI…)" if u.strip() else "Inconnu"

# centroïdes des parcelles (cadastre Etalab)
feats = {f["properties"]["id"]: f for f in json.load(gzip.open(CADASTRE))["features"]}

def centroid(geom):
    polys = geom["coordinates"] if geom["type"] == "MultiPolygon" else [geom["coordinates"]]
    A = cx = cy = 0.0
    for poly in polys:
        ring = poly[0]
        for (x0, y0), (x1, y1) in zip(ring, ring[1:]):
            c = x0 * y1 - x1 * y0
            A += c; cx += (x0 + x1) * c; cy += (y0 + y1) * c
    A /= 2
    return round(cx / (6 * A), 6), round(cy / (6 * A), 6)

def idu(parcelle):
    return INSEE + PREFIXE + parcelle[0].rjust(2, "0") + parcelle[1:].rjust(4, "0")

MOTIFS_V3 = {
    "Défaut de sécurité sanitaire": "Défaut de sécurité sanitaire",
    "Installation sous-dimensionnée": "Installation sous-dimensionnée",
    "Absence d'installation": "Absence d'installation",
    "Défaut de structure et de fermeture": "Défaut de structure ou de fermeture",
    "Défaut d'usure et d'entretien": "Défaut d'entretien ou d'usure",
    "Installation incomplète, significativement sous dimensionnée, dysfonctionnement majeur":
        "Installation incomplète, significativement sous-dimensionnée ou dysfonctionnement majeur",
}

installations, controles = [], []
n = 0
for d in rows:
    if d["row"] in absorbed:
        continue
    n += 1
    iid = f"{INSEE}-{n:04d}"
    obs = []
    voie = d["voie"].strip()
    if voie in VOIE_BAN:
        obs.append(f"Voie V3 : « {voie} » (alignée sur la BAN)")
        voie = VOIE_BAN[voie]
    if voie in ("Route de Druval",) and d["num"] == 1418:
        obs.append("Doublon possible : deux parcelles (A0034 et A0143) au n° 1418 Route de Druval – à vérifier")
    if voie in ("Cour du Four", "Jardin des Vignes", "Les Beauquets", "Lieu de Beaucage", "Cour de l'ancien Presbytère"):
        obs.append("Voie absente de la BAN (lieu-dit ?) – à vérifier")
    if d["num"] is None:
        obs.append("N° de voie manquant en V3")
    autres = ""
    if d["row"] in merged_pairs:
        others = [rows[x - 4]["parcelle"] for x in merged_pairs[d["row"]]]
        autres = "; ".join(others)
        obs.append(f"Installation sur plusieurs parcelles ({d['parcelle']}, {autres}) : cellules fusionnées en V3 – à confirmer")
    lon, lat = centroid(feats[idu(d["parcelle"])]["geometry"])
    cat = categorie(d["proprio"])
    occ = "Propriétaire non résident" if d["adr_sec"] and str(d["adr_sec"]).strip() else (
        "Résidence principale" if cat == "Particulier" else "Inconnu")
    installations.append(dict(id=iid, num=d["num"], voie=voie, section=d["parcelle"][0],
                              numero=int(d["parcelle"][1:]), autres=autres, cat=cat, occ=occ,
                              lon=lon, lat=lat, obs=" | ".join(obs)))
    if d["fait"] or d["conf"]:
        conf = (d["conf"] or "").strip()
        res = "Conforme" if conf.lower().startswith("conforme") else "Non conforme"
        an = re.search(r"(\d{4})", conf)
        motif = classe = ""
        if d["raison"]:
            m = re.match(r"\s*(.*?)\s*\((\d)\)\s*$", d["raison"])
            motif = MOTIFS_V3.get(m.group(1), m.group(1))
            classe = m.group(2)
        cobs = [f"Repris de la V3 : « {d['conf'].strip()} »"]
        if an:
            cobs.append(f"contrôle de {an.group(1)}")
        cobs.append("date exacte à compléter")
        controles.append(dict(iid=iid, res=res, motif=motif, classe=classe, obs=" – ".join(cobs)))

# ---------- listes ----------
LISTES = {
    "Catégorie propriétaire": ["Particulier", "Commune", "État / établissement public",
                               "Personne morale (société, SCI…)", "Inconnu"],
    "Occupation": ["Résidence principale", "Propriétaire non résident", "Inconnu"],
    "Oui / Non": ["Oui", "Non"],
    "Type de filière": ["Fosse toutes eaux + épandage", "Fosse toutes eaux + filtre à sable",
                        "Fosse toutes eaux + tertre", "Filtre compact agréé", "Microstation agréée",
                        "Filtre planté agréé", "Fosse septique / ancienne filière", "Puisard / rejet direct",
                        "Toilettes sèches", "Inconnue"],
    "Type de contrôle": ["Fonctionnement et entretien (périodique)", "Vente immobilière",
                         "Conception", "Bonne exécution (réalisation)", "Contre-visite"],
    "Résultat": ["Conforme", "Non conforme"],
    "Motif de non-conformité": [
        "Absence d'installation",
        "Défaut de sécurité sanitaire",
        "Défaut de structure ou de fermeture",
        "Implantation à moins de 35 m d'un captage d'eau",
        "Installation incomplète, significativement sous-dimensionnée ou dysfonctionnement majeur",
        "Installation sous-dimensionnée",
        "Défaut d'entretien ou d'usure",
        "Rejet en milieu superficiel non autorisé",
        "Autre (préciser en observation)"],
    "Classement": ["1 - Danger sanitaire ou risque environnemental avéré",
                   "2 - Non-conformité sans danger avéré"],
}
CLASSES = LISTES["Classement"]
for c in controles:
    if c["classe"]:
        c["classe"] = CLASSES[int(c["classe"]) - 1]

# ---------- classeur ----------
wb = openpyxl.Workbook()
ws_lm = wb.active; ws_lm.title = "Lisez-moi"
ws_tb = wb.create_sheet("Tableau de bord")
ws_in = wb.create_sheet("Installations")
ws_ct = wb.create_sheet("Contrôles")
ws_co = wb.create_sheet("Communes")
ws_li = wb.create_sheet("Listes et paramètres")

# ----- Listes et paramètres -----
ws = ws_li
ws["A1"] = "Listes de valeurs (menus déroulants) et paramètres de calcul"; ws["A1"].font = f_title
ws["A2"] = "Vous pouvez compléter une liste en ajoutant une valeur sous la dernière (jusqu'à la ligne 30). Ne renommez pas une valeur déjà utilisée."
ws["A2"].font = f_note
list_ranges = {}
for j, (name, vals) in enumerate(LISTES.items()):
    col = get_column_letter(1 + j)
    h = ws[f"{col}4"]; h.value = name; h.font = f_head; h.fill = fill_in_head; h.alignment = center; h.border = border
    for i in range(30):
        c = ws[f"{col}{5 + i}"]
        c.value = vals[i] if i < len(vals) else None
        c.font = f_norm; c.fill = fill_in; c.border = border; c.alignment = wrap_top
    list_ranges[name] = f"'Listes et paramètres'!${col}$5:${col}$34"
    ws.column_dimensions[col].width = 30
ws.row_dimensions[4].height = 30

pr = 38
ws[f"A{pr}"] = "Paramètres de calcul"; ws[f"A{pr}"].font = f_sub
params = [
    ("P_PERIODICITE", "Périodicité du contrôle de fonctionnement (années)", 10,
     "Arrêté du 27 avril 2012 : 10 ans maximum. À aligner sur le règlement de service du SPANC."),
    ("P_DELAI_CLASSE1", "Délai de travaux – classe 1 (années)", 4,
     "Arrêté du 27 avril 2012 : travaux sous 4 ans en cas de danger sanitaire ou de risque environnemental avéré."),
    ("P_DELAI_VENTE", "Délai de travaux après une vente (années)", 1,
     "Arrêté du 27 avril 2012 : travaux sous 1 an après la signature de l'acte de vente."),
]
for k, (nm, label, val, src) in enumerate(params):
    r = pr + 1 + k
    ws[f"A{r}"] = label; ws[f"A{r}"].font = f_norm; ws[f"A{r}"].border = border
    c = ws[f"B{r}"]; c.value = val; c.font = Font(name=FONT, size=10, color="0000FF", bold=True)
    c.fill = fill_in; c.border = border; c.alignment = Alignment(horizontal="center")
    ws[f"C{r}"] = src; ws[f"C{r}"].font = f_note
    wb.defined_names[nm] = DefinedName(nm, attr_text=f"'Listes et paramètres'!$B${r}")
ws.freeze_panes = "A5"

# ----- Communes -----
ws = ws_co
heads = [("Code INSEE", 12, True), ("Commune", 26, True), ("Préfixe cadastral", 12, True),
         ("Code EPCI", 13, True), ("Observations", 50, True),
         ("Nb installations", 13, False)]
for j, (h, w, inp) in enumerate(heads, 1):
    c = ws.cell(1, j, h); c.font = f_head; c.fill = fill_in_head if inp else fill_calc_head
    c.alignment = center; c.border = border
    ws.column_dimensions[get_column_letter(j)].width = w
ws.row_dimensions[1].height = 30
for i in range(N_COMM):
    r = 2 + i
    for j in range(1, 6):
        c = ws.cell(r, j); c.font = f_norm; c.fill = fill_in; c.border = border
    ws.cell(r, 1).number_format = "@"; ws.cell(r, 3).number_format = "@"; ws.cell(r, 4).number_format = "@"
    c = ws.cell(r, 6, f'=IF(A{r}="","",COUNTIF(Installations!$B$2:$B${N_INST + 1},A{r}))')
    c.font = f_norm; c.fill = fill_calc; c.border = border
ws["A2"], ws["B2"], ws["C2"], ws["D2"] = INSEE, COMMUNE, PREFIXE, EPCI
ws["E2"] = "Préfixe 000 = cas général (hors communes associées/fusionnées)"
ws.freeze_panes = "A2"
ws.auto_filter.ref = f"A1:F{N_COMM + 1}"

# ----- Installations -----
CT = "Contrôles"
CB, CG, CH, CJ, CK, CL, CO = (f"{CT}!${x}$2:${x}${N_CTRL + 1}" for x in "BGHJKLO")
inst_cols = [
    # (en-tête, largeur, saisie?, liste, format, commentaire)
    ("ID installation", 13, True, None, "@", "Identifiant unique : code INSEE + n° d'ordre sur 4 chiffres (ex. 14550-0062). Ne jamais le modifier ni le réutiliser."),
    ("Code INSEE", 10, True, "communes", "@", "Choisir dans la liste (onglet Communes)."),
    ("Commune", 18, False, None, None, None),
    ("N° voie", 8, True, None, "0", None),
    ("Voie", 30, True, None, None, "Libellé de la Base Adresse Nationale de préférence."),
    ("Section", 8, True, None, "@", "Section cadastrale (ex. A, AB)."),
    ("N° parcelle", 9, True, None, "0", "Numéro de parcelle sans les zéros (ex. 73 pour A0073)."),
    ("Autres parcelles", 14, True, None, "@", "Si l'installation s'étend sur d'autres parcelles : section+numéro séparés par « ; » (ex. B0091; B0093)."),
    ("IDU parcelle (calculé)", 17, False, None, None, "Identifiant cadastral national (14 caractères) : sert à relier l'installation à la carte."),
    ("Catégorie propriétaire", 22, True, "Catégorie propriétaire", None, "Aucun nom de propriétaire dans ce fichier."),
    ("Occupation", 20, True, "Occupation", None, "« Propriétaire non résident » : le propriétaire habite ailleurs (résidence secondaire, location…)."),
    ("Bâti", 7, True, "Oui / Non", None, None),
    ("Type de filière", 24, True, "Type de filière", None, None),
    ("Longitude", 11, True, None, "0.000000", "WGS84. Pré-rempli avec le centre de la parcelle principale (cadastre Etalab) ; à remplacer par la position du dispositif si elle est connue."),
    ("Latitude", 11, True, None, "0.000000", None),
    ("Observations", 45, True, None, None, None),
    ("Nb contrôles réalisés", 10, False, None, "0", None),
    ("Date dernier contrôle", 12, False, None, DATE_FMT, "Date du dernier contrôle réalisé saisi pour cette installation (dernière ligne avec un résultat dans l'onglet Contrôles)."),
    ("Dernier résultat", 14, False, None, None, None),
    ("Dernier classement", 22, False, None, None, None),
    ("Date limite travaux", 12, False, None, DATE_FMT, None),
    ("Prochain contrôle", 12, False, None, DATE_FMT, None),
    ("Statut", 16, False, None, None, "Statut affiché sur la future carte : Non contrôlée / Conforme / Non conforme."),
    ("Contrôle programmé", 11, False, None, None, None),
    ("Alerte", 26, False, None, None, None),
    ("Ligne dernier contrôle (technique)", 11, False, None, "0", "Colonne technique utilisée par les formules. Ne pas modifier."),
]
ws = ws_in
for j, (h, w, inp, lst, fmt, com) in enumerate(inst_cols, 1):
    c = ws.cell(1, j, h); c.font = f_head; c.fill = fill_in_head if inp else fill_calc_head
    c.alignment = center; c.border = border
    if com:
        c.comment = Comment(com, "Modèle V4")
    ws.column_dimensions[get_column_letter(j)].width = w
ws.row_dimensions[1].height = 45

def inst_formulas(r):
    Z = f"$Z{r}"
    last = lambda col: f'IF($Z{r}="","",IF(INDEX({CT}!${col}$1:${col}${N_CTRL + 1},{Z})="","",INDEX({CT}!${col}$1:${col}${N_CTRL + 1},{Z})))'
    return {
        "C": f'=IF(B{r}="","",IFERROR(INDEX(Communes!$B$2:$B${N_COMM + 1},MATCH(B{r},Communes!$A$2:$A${N_COMM + 1},0)),"Code inconnu"))',
        "I": f'=IF(OR(B{r}="",F{r}="",G{r}=""),"",B{r}&IFERROR(INDEX(Communes!$C$2:$C${N_COMM + 1},MATCH(B{r},Communes!$A$2:$A${N_COMM + 1},0)),"000")&RIGHT("00"&F{r},2)&TEXT(G{r},"0000"))',
        "Q": f'=IF(A{r}="","",COUNTIFS({CB},A{r},{CH},"<>"))',
        "R": "=" + last("G"),
        "S": "=" + last("H"),
        "T": "=" + last("J"),
        "U": "=" + last("K"),
        "V": "=" + last("L"),
        "W": f'=IF(A{r}="","",IF(Q{r}=0,"Non contrôlée",S{r}))',
        "X": f'=IF(A{r}="","",IF(COUNTIFS({CB},A{r},{CO},"Programmé")>0,"Oui",""))',
        "Y": (f'=IF(A{r}="","",IF(AND(U{r}<>"",N(U{r})<TODAY()),"Travaux hors délai",'
              f'IF(AND(V{r}<>"",N(V{r})<TODAY()),"Contrôle à refaire",'
              f'IF(AND(Q{r}>0,R{r}=""),"Date de contrôle à compléter",""))))'),
        "Z": f'=IF(OR(A{r}="",N(Q{r})=0),"",SUMPRODUCT(MAX(({CB}=A{r})*({CH}<>"")*ROW({CB}))))',
    }

for i in range(N_INST):
    r = 2 + i
    fs = inst_formulas(r)
    for j, (h, w, inp, lst, fmt, com) in enumerate(inst_cols, 1):
        col = get_column_letter(j)
        c = ws.cell(r, j)
        if not inp:
            c.value = fs[col]
        c.font = f_norm; c.border = border
        c.fill = fill_in if inp else fill_calc
        if fmt:
            c.number_format = fmt
for i, d in enumerate(installations):
    r = 2 + i
    vals = {"A": d["id"], "B": INSEE, "D": d["num"], "E": d["voie"], "F": d["section"], "G": d["numero"],
            "H": d["autres"] or None, "J": d["cat"], "K": d["occ"], "L": "Oui", "M": None,
            "N": d["lon"], "O": d["lat"], "P": d["obs"] or None}
    for col, v in vals.items():
        ws[f"{col}{r}"] = v
ws.freeze_panes = "C2"
ws.auto_filter.ref = f"A1:{get_column_letter(len(inst_cols))}{N_INST + 1}"

# ----- Contrôles -----
ctrl_cols = [
    ("ID contrôle", 11, True, None, "@", "Identifiant unique du contrôle (ex. C-000011)."),
    ("ID installation", 13, True, "installations", "@", "Choisir l'installation contrôlée (onglet Installations)."),
    ("Commune", 16, False, None, None, None),
    ("Adresse", 32, False, None, None, None),
    ("Type de contrôle", 26, True, "Type de contrôle", None, None),
    ("Date programmée", 12, True, None, DATE_FMT, None),
    ("Date de réalisation", 12, True, None, DATE_FMT, "Date de la visite. Sans date, le prochain contrôle et la date limite de travaux ne peuvent pas être calculés."),
    ("Résultat", 13, True, "Résultat", None, "À remplir une fois le contrôle réalisé. Une ligne avec un résultat compte comme contrôle réalisé."),
    ("Motif de non-conformité", 34, True, "Motif de non-conformité", None, "Motif principal ; préciser les autres en observation."),
    ("Classement", 26, True, "Classement", None, "Reprend les mentions (1) et (2) de la V3. Signification à confirmer par le service."),
    ("Date limite travaux", 12, False, None, DATE_FMT, "Vente : date + délai vente. Classe 1 : date + délai classe 1. Sinon vide. Paramètres dans l'onglet Listes et paramètres."),
    ("Prochain contrôle", 12, False, None, DATE_FMT, "Date de réalisation + périodicité."),
    ("Date envoi rapport / courrier", 12, True, None, DATE_FMT, None),
    ("Observations", 45, True, None, None, None),
    ("Statut du contrôle", 16, False, None, None, None),
]
ws = ws_ct
for j, (h, w, inp, lst, fmt, com) in enumerate(ctrl_cols, 1):
    c = ws.cell(1, j, h); c.font = f_head; c.fill = fill_in_head if inp else fill_calc_head
    c.alignment = center; c.border = border
    if com:
        c.comment = Comment(com, "Modèle V4")
    ws.column_dimensions[get_column_letter(j)].width = w
ws.row_dimensions[1].height = 45
IA = f"Installations!$A$2:$A${N_INST + 1}"
def ctrl_formulas(r):
    m = f"MATCH(B{r},{IA},0)"
    return {
        "C": f'=IF(B{r}="","",IFERROR(INDEX(Installations!$C$2:$C${N_INST + 1},{m}),"ID inconnu"))',
        "D": f'=IF(B{r}="","",IFERROR(TRIM(INDEX(Installations!$D$2:$D${N_INST + 1},{m})&" "&INDEX(Installations!$E$2:$E${N_INST + 1},{m})),""))',
        "K": (f'=IF(OR(G{r}="",H{r}<>"Non conforme"),"",IF(E{r}="Vente immobilière",EDATE(G{r},12*P_DELAI_VENTE),'
              f'IF(LEFT(J{r},1)="1",EDATE(G{r},12*P_DELAI_CLASSE1),"")))'),
        "L": f'=IF(G{r}="","",EDATE(G{r},12*P_PERIODICITE))',
        "O": f'=IF(B{r}="","",IF(H{r}<>"","Réalisé",IF(G{r}<>"","Résultat à saisir",IF(F{r}<>"","Programmé","À programmer"))))',
    }
for i in range(N_CTRL):
    r = 2 + i
    fs = ctrl_formulas(r)
    for j, (h, w, inp, lst, fmt, com) in enumerate(ctrl_cols, 1):
        col = get_column_letter(j)
        c = ws.cell(r, j)
        if not inp:
            c.value = fs[col]
        c.font = f_norm; c.border = border
        c.fill = fill_in if inp else fill_calc
        if fmt:
            c.number_format = fmt
for i, d in enumerate(controles):
    r = 2 + i
    vals = {"A": f"C-{i + 1:06d}", "B": d["iid"], "E": "Fonctionnement et entretien (périodique)",
            "H": d["res"], "I": d["motif"] or None, "J": d["classe"] or None, "N": d["obs"]}
    for col, v in vals.items():
        ws[f"{col}{r}"] = v
ws.freeze_panes = "C2"
ws.auto_filter.ref = f"A1:{get_column_letter(len(ctrl_cols))}{N_CTRL + 1}"

# ----- validations -----
def add_dv(ws, formula, rng, prompt=None):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True)
    dv.error = "Valeur hors liste. Choisissez dans le menu déroulant ou complétez l'onglet Listes et paramètres."
    dv.errorTitle = "Valeur non autorisée"; dv.showErrorMessage = True
    ws.add_data_validation(dv); dv.add(rng)

for sheet, cols, nrows in ((ws_in, inst_cols, N_INST), (ws_ct, ctrl_cols, N_CTRL)):
    for j, (h, w, inp, lst, fmt, com) in enumerate(cols, 1):
        if not lst:
            continue
        col = get_column_letter(j)
        f = {"communes": f"Communes!$A$2:$A${N_COMM + 1}", "installations": IA}.get(lst) or list_ranges[lst]
        add_dv(sheet, f"={f}", f"{col}2:{col}{nrows + 1}")
for col in ("F", "G", "M"):
    dv = DataValidation(type="date", operator="between", formula1="DATE(1990,1,1)", formula2="DATE(2100,12,31)", allow_blank=True)
    dv.error = "Saisir une date (jj/mm/aaaa)."; dv.showErrorMessage = True
    ws_ct.add_data_validation(dv); dv.add(f"{col}2:{col}{N_CTRL + 1}")

# ----- mises en forme conditionnelles -----
green = PatternFill("solid", fgColor="C6EFCE"); red = PatternFill("solid", fgColor="FFC7CE")
orange = PatternFill("solid", fgColor="FFEB9C"); grey = PatternFill("solid", fgColor="D9D9D9")
rng = f"W2:W{N_INST + 1}"
ws_in.conditional_formatting.add(rng, FormulaRule(formula=['$W2="Conforme"'], fill=green))
ws_in.conditional_formatting.add(rng, FormulaRule(formula=['$W2="Non conforme"'], fill=red))
ws_in.conditional_formatting.add(rng, FormulaRule(formula=['$W2="Non contrôlée"'], fill=grey))
ws_in.conditional_formatting.add(f"Y2:Y{N_INST + 1}", FormulaRule(formula=['$Y2<>""'], fill=orange))
ws_in.conditional_formatting.add(f"I2:I{N_INST + 1}", FormulaRule(formula=['AND($B2<>"",$I2="",$A2<>"")'], fill=orange))
ws_ct.conditional_formatting.add(f"H2:H{N_CTRL + 1}", FormulaRule(formula=['$H2="Conforme"'], fill=green))
ws_ct.conditional_formatting.add(f"H2:H{N_CTRL + 1}", FormulaRule(formula=['$H2="Non conforme"'], fill=red))
ws_ct.conditional_formatting.add(f"G2:G{N_CTRL + 1}", FormulaRule(formula=['AND($H2<>"",$G2="")'], fill=orange))
ws_ct.conditional_formatting.add(f"J2:J{N_CTRL + 1}", FormulaRule(formula=['AND($H2="Non conforme",$J2="")'], fill=orange))

# ----- Tableau de bord -----
ws = ws_tb
ws["A1"] = "Suivi des contrôles d'assainissement non collectif – tableau de bord"; ws["A1"].font = f_title
ws["A2"] = '="Situation au "&TEXT(TODAY(),"dd/mm/yyyy")'; ws["A2"].font = f_note
tb_heads = ["Code INSEE", "Commune", "Installations", "Contrôlées", "Non contrôlées", "Conformes",
            "Non conformes", "dont classe 1", "dont classe 2", "Taux de couverture", "Taux de conformité",
            "Contrôles programmés", "Travaux hors délai", "Contrôles à refaire", "Dates à compléter"]
widths = [11, 22, 12, 11, 11, 11, 12, 11, 11, 12, 12, 12, 12, 12, 12]
HR = 4
for j, h in enumerate(tb_heads, 1):
    c = ws.cell(HR, j, h); c.font = f_head; c.fill = fill_calc_head; c.alignment = center; c.border = border
    ws.column_dimensions[get_column_letter(j)].width = widths[j - 1]
ws.row_dimensions[HR].height = 32
IB = f"Installations!$B$2:$B${N_INST + 1}"
IW = f"Installations!$W$2:$W${N_INST + 1}"
IT = f"Installations!$T$2:$T${N_INST + 1}"
IX = f"Installations!$X$2:$X${N_INST + 1}"
IY = f"Installations!$Y$2:$Y${N_INST + 1}"

def tb_row(r, crit):
    """crit : critère sur le code INSEE ('A5' ou '"*"' pour le total)"""
    return {
        3: f"=COUNTIFS({IB},{crit})",
        4: f"=C{r}-E{r}",
        5: f'=COUNTIFS({IB},{crit},{IW},"Non contrôlée")',
        6: f'=COUNTIFS({IB},{crit},{IW},"Conforme")',
        7: f'=COUNTIFS({IB},{crit},{IW},"Non conforme")',
        8: f'=COUNTIFS({IB},{crit},{IW},"Non conforme",{IT},"1*")',
        9: f'=COUNTIFS({IB},{crit},{IW},"Non conforme",{IT},"2*")',
        10: f'=IF(C{r}=0,"",D{r}/C{r})',
        11: f'=IF(D{r}=0,"",F{r}/D{r})',
        12: f'=COUNTIFS({IB},{crit},{IX},"Oui")',
        13: f'=COUNTIFS({IB},{crit},{IY},"Travaux hors délai")',
        14: f'=COUNTIFS({IB},{crit},{IY},"Contrôle à refaire")',
        15: f'=COUNTIFS({IB},{crit},{IY},"Date de contrôle à compléter")',
    }
tr = HR + 1
ws.cell(tr, 1, "TOTAL"); ws.cell(tr, 2, "Territoire")
for k, f in tb_row(tr, '"?*"').items():
    ws.cell(tr, k, f)
for j in range(1, 16):
    c = ws.cell(tr, j); c.font = f_bold; c.border = border; c.fill = PatternFill("solid", fgColor="DDEBF7")
for i in range(N_COMM):
    r = tr + 1 + i
    ws.cell(r, 1, f'=IF(Communes!A{2 + i}="","",Communes!A{2 + i})')
    ws.cell(r, 2, f'=IF(A{r}="","",Communes!B{2 + i})')
    for k, f in tb_row(r, f"A{r}").items():
        ws.cell(r, k, f'=IF($A{r}="","",{f[1:]})')
    for j in range(1, 16):
        c = ws.cell(r, j); c.font = f_norm; c.border = border
for r in range(tr, tr + 1 + N_COMM):
    ws.cell(r, 10).number_format = "0.0%"; ws.cell(r, 11).number_format = "0.0%"
    for j in range(3, 10):
        ws.cell(r, j).number_format = "0"
    for j in range(12, 16):
        ws.cell(r, j).number_format = "0"
ws.freeze_panes = f"C{tr + 1}"
nr = tr + N_COMM + 2
ws.cell(nr, 1, "Taux de couverture = installations contrôlées au moins une fois / installations recensées. "
               "Taux de conformité = conformes / contrôlées (statut du dernier contrôle réalisé).").font = f_note

# ----- Lisez-moi -----
ws = ws_lm
ws.column_dimensions["A"].width = 3; ws.column_dimensions["B"].width = 28; ws.column_dimensions["C"].width = 95
lines = [
    ("t", "Suivi des contrôles d'assainissement non collectif (ANC) – modèle V4"),
    ("n", "Version restructurée de « Liste contrôles Rumesnil V3 ». Conçue pour plusieurs communes et pour alimenter un futur outil cartographique."),
    ("", ""),
    ("s", "Organisation du classeur"),
    ("r", "Tableau de bord", "Indicateurs par commune et pour tout le territoire. Entièrement calculé : rien à saisir."),
    ("r", "Installations", "UNE LIGNE PAR INSTALLATION. Adresse, parcelle, caractéristiques. Les colonnes grises (statut, dernier contrôle, alertes…) se calculent seules à partir de l'onglet Contrôles."),
    ("r", "Contrôles", "UNE LIGNE PAR CONTRÔLE (visite). Une installation contrôlée plusieurs fois a plusieurs lignes : l'historique est conservé."),
    ("r", "Communes", "Liste des communes du territoire (code INSEE, nom, préfixe cadastral). À compléter avant d'ajouter des installations d'une nouvelle commune."),
    ("r", "Listes et paramètres", "Valeurs des menus déroulants et paramètres réglementaires (périodicité, délais de travaux)."),
    ("", ""),
    ("s", "Code couleur"),
    ("c1", "En-tête bleu foncé, cellule crème", "Colonne à saisir."),
    ("c2", "En-tête gris, cellule grise", "Colonne calculée : ne pas modifier, ne pas effacer."),
    ("c3", "Cellule orange", "Information manquante ou alerte (date à compléter, classement manquant, travaux hors délai…)."),
    ("", ""),
    ("s", "Règles de saisie"),
    ("r", "1.", "Ne jamais fusionner de cellules, ne jamais insérer de lignes de titre ou de total dans les onglets de données."),
    ("r", "2.", "Une nouvelle installation : ajouter une ligne dans Installations avec un ID unique (code INSEE + n° d'ordre sur 4 chiffres, ex. 14550-0062)."),
    ("r", "3.", "Un nouveau contrôle : ajouter une ligne dans Contrôles, choisir l'ID installation, le type de contrôle et la date programmée. Après la visite : date de réalisation, résultat, motif et classement."),
    ("r", "4.", "Ne pas écraser un ancien contrôle : un contrôle périodique ou une contre-visite est une nouvelle ligne."),
    ("r", "5.", "Le « dernier contrôle » d'une installation est la dernière ligne qui a un résultat dans l'onglet Contrôles : saisir les contrôles dans l'ordre chronologique."),
    ("r", "6.", "Une installation sur plusieurs parcelles : parcelle principale en Section / N° parcelle, les autres dans « Autres parcelles »."),
    ("r", "7.", "Données personnelles : aucun nom, prénom ni adresse personnelle de propriétaire dans ce fichier. Seules la catégorie de propriétaire et l'occupation sont conservées."),
    ("r", "8.", "Formules préparées pour 1 500 installations et 5 000 contrôles."),
    ("", ""),
    ("s", "Reprise des données de la V3 (Rumesnil)"),
    ("r", "Installations", f"{len(installations)} installations reprises (62 lignes en V3 : B0092 et B0091 au 72 Route de Repentigny avaient des cellules fusionnées et sont regroupées en une installation)."),
    ("r", "Parcelles", "Les 62 parcelles ont été vérifiées dans le cadastre Etalab (commune 14550). Longitude / latitude = centre de la parcelle principale."),
    ("r", "Voies", "Libellés alignés sur la Base Adresse Nationale quand c'était sûr ; l'ancien libellé est noté en observation."),
    ("r", "Contrôles", f"{len(controles)} contrôles repris. La V3 ne donnait pas de date : les dates de réalisation sont à compléter (signalées en orange). L'année, quand elle était connue, est notée en observation."),
    ("r", "Propriétaires", "Noms supprimés. Catégorie déduite du libellé V3 ; « Propriétaire non résident » quand une adresse principale différente figurait en V3."),
    ("", ""),
    ("s", "Points à confirmer par le service"),
    ("r", "Classement (1) / (2)", "Interprété comme : 1 = danger sanitaire ou risque environnemental avéré (travaux sous 4 ans), 2 = non-conformité sans danger avéré (travaux sous 1 an en cas de vente)."),
    ("r", "Périodicité", "10 ans par défaut : à aligner sur le règlement de service du SPANC (onglet Listes et paramètres)."),
    ("r", "Colonnes V3 non reprises", "« Conception » et « Envoi courrier » étaient vides. La conception est devenue un type de contrôle ; l'envoi du courrier une date dans Contrôles."),
    ("r", "Adresses", "Voir la colonne Observations de l'onglet Installations (doublon possible au 1418 Route de Druval, lieux-dits absents de la BAN, n° de voie manquants)."),
]
r = 1
for ln in lines:
    kind = ln[0]
    if kind == "t":
        ws.cell(r, 2, ln[1]).font = f_title
    elif kind == "n":
        ws.cell(r, 2, ln[1]).font = f_note
    elif kind == "s":
        ws.cell(r, 2, ln[1]).font = f_sub
    elif kind in ("r", "c1", "c2", "c3"):
        a = ws.cell(r, 2, ln[1]); b = ws.cell(r, 3, ln[2])
        a.font = f_bold; b.font = f_norm; a.alignment = wrap_top; b.alignment = wrap_top
        if kind == "c1":
            a.fill = fill_in
        elif kind == "c2":
            a.fill = fill_calc
        elif kind == "c3":
            a.fill = orange
    r += 1
ws.sheet_view.showGridLines = False

for s in (ws_lm, ws_tb):
    s.sheet_view.showGridLines = False
ws_lm.sheet_properties.tabColor = "1F4E78"
ws_tb.sheet_properties.tabColor = "1F4E78"
ws_li.sheet_properties.tabColor = "7F7F7F"
ws_co.sheet_properties.tabColor = "7F7F7F"
wb.active = 0
wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print("installations", len(installations), "controles", len(controles))
