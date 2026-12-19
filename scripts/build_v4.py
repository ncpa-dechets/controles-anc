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
    "Zone à enjeu": ["Non", "Enjeu sanitaire", "Enjeu environnemental", "Enjeux sanitaire et environnemental", "Inconnu"],
}
CLASSES = LISTES["Classement"]
for c in controles:
    if c["classe"]:
        c["classe"] = CLASSES[int(c["classe"]) - 1]

# ---------- classeur ----------
wb = openpyxl.Workbook()
ws_lm = wb.active; ws_lm.title = "Lisez-moi"
ws_tb = wb.create_sheet("Tableau de bord")
ws_bi = wb.create_sheet("Bilan annuel")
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
# Les colonnes sont désignées par une clé ; les lettres sont calculées (on peut insérer une colonne sans casser les formules).
def letters(cols):
    return {c[0]: get_column_letter(i + 1) for i, c in enumerate(cols)}

inst_cols = [
    # (clé, en-tête, largeur, saisie?, liste, format, commentaire)
    ("id", "ID installation", 13, True, None, "@", "Identifiant unique : code INSEE + n° d'ordre sur 4 chiffres (ex. 14550-0062). Ne jamais le modifier ni le réutiliser."),
    ("insee", "Code INSEE", 10, True, "communes", "@", "Choisir dans la liste (onglet Communes)."),
    ("commune", "Commune", 18, False, None, None, None),
    ("num", "N° voie", 8, True, None, "0", None),
    ("voie", "Voie", 30, True, None, None, "Libellé de la Base Adresse Nationale de préférence."),
    ("section", "Section", 8, True, None, "@", "Section cadastrale (ex. A, AB)."),
    ("numero", "N° parcelle", 9, True, None, "0", "Numéro de parcelle sans les zéros (ex. 73 pour A0073)."),
    ("autres", "Autres parcelles", 14, True, None, "@", "Si l'installation s'étend sur d'autres parcelles : section+numéro séparés par « ; » (ex. B0091; B0093)."),
    ("idu", "IDU parcelle (calculé)", 17, False, None, None, "Identifiant cadastral national (14 caractères) : sert à relier l'installation à la carte."),
    ("cat", "Catégorie propriétaire", 22, True, "Catégorie propriétaire", None, "Aucun nom de propriétaire dans ce fichier."),
    ("occ", "Occupation", 20, True, "Occupation", None, "« Propriétaire non résident » : le propriétaire habite ailleurs (résidence secondaire, location…)."),
    ("bati", "Bâti", 7, True, "Oui / Non", None, None),
    ("filiere", "Type de filière", 24, True, "Type de filière", None, None),
    ("hab", "Nb habitants (estimation)", 11, True, None, "0", "Nombre d'habitants desservis par l'installation (estimation). Sert à l'indicateur RPQS D301.0."),
    ("eh", "Capacité (EH)", 9, True, None, "0", "Capacité de l'installation en équivalent-habitants, si connue."),
    ("enjeu", "Zone à enjeu", 20, True, "Zone à enjeu", None, "Zone à enjeu sanitaire ou environnemental (arrêté du 27 avril 2012) : détermine le classement et le délai de travaux."),
    ("lon", "Longitude", 11, True, None, "0.000000", "WGS84. Pré-rempli avec le centre de la parcelle principale (cadastre Etalab) ; à remplacer par la position du dispositif si elle est connue."),
    ("lat", "Latitude", 11, True, None, "0.000000", None),
    ("obs", "Observations", 45, True, None, None, None),
    ("nb", "Nb contrôles réalisés", 10, False, None, "0", None),
    ("dlast", "Date dernier contrôle", 12, False, None, DATE_FMT, "Date du dernier contrôle réalisé saisi pour cette installation (dernière ligne avec un résultat dans l'onglet Contrôles)."),
    ("rlast", "Dernier résultat", 14, False, None, None, None),
    ("clast", "Dernier classement", 22, False, None, None, None),
    ("limite", "Date limite travaux", 12, False, None, DATE_FMT, None),
    ("prochain", "Prochain contrôle", 12, False, None, DATE_FMT, None),
    ("statut", "Statut", 16, False, None, None, "Statut actuel, affiché sur la carte : Non contrôlée / Conforme / Non conforme."),
    ("prog", "Contrôle programmé", 11, False, None, None, None),
    ("alerte", "Alerte", 26, False, None, None, None),
    ("bstatut", "Statut au 31/12 (année du bilan)", 22, False, None, None, "Statut au 31 décembre de l'année choisie dans l'onglet Bilan annuel (contrôles datés jusqu'à cette date)."),
    ("zline", "Ligne dernier contrôle (technique)", 11, False, None, "0", "Colonne technique utilisée par les formules. Ne pas modifier."),
    ("bline", "Ligne dernier contrôle au 31/12 (technique)", 11, False, None, "0", "Colonne technique utilisée par les formules. Ne pas modifier."),
]
ctrl_cols = [
    ("id", "ID contrôle", 11, True, None, "@", "Identifiant unique du contrôle (ex. C-000011)."),
    ("inst", "ID installation", 13, True, "installations", "@", "Choisir l'installation contrôlée (onglet Installations)."),
    ("insee", "Code INSEE (calculé)", 10, False, None, None, None),
    ("commune", "Commune", 16, False, None, None, None),
    ("adresse", "Adresse", 32, False, None, None, None),
    ("type", "Type de contrôle", 26, True, "Type de contrôle", None, None),
    ("ddem", "Date de la demande", 12, True, None, DATE_FMT, "Date de réception de la demande (vente, permis, dossier de conception…). Permet de mesurer le délai de réponse. Vide pour les contrôles périodiques à l'initiative du service."),
    ("dprog", "Date programmée", 12, True, None, DATE_FMT, None),
    ("dreal", "Date de réalisation", 12, True, None, DATE_FMT, "Date de la visite. Sans date, le contrôle n'est rattaché à aucune année du bilan, et le prochain contrôle et la date limite de travaux ne peuvent pas être calculés."),
    ("res", "Résultat", 13, True, "Résultat", None, "À remplir une fois le contrôle réalisé. Une ligne avec un résultat compte comme contrôle réalisé."),
    ("motif", "Motif de non-conformité", 34, True, "Motif de non-conformité", None, "Motif principal ; préciser les autres en observation."),
    ("classe", "Classement", 26, True, "Classement", None, "Reprend les mentions (1) et (2) de la V3. Signification à confirmer par le service."),
    ("limite", "Date limite travaux", 12, False, None, DATE_FMT, "Vente : date + délai vente. Classe 1 : date + délai classe 1. Sinon vide. Paramètres dans l'onglet Listes et paramètres."),
    ("prochain", "Prochain contrôle", 12, False, None, DATE_FMT, "Date de réalisation + périodicité."),
    ("denvoi", "Date envoi rapport / courrier", 12, True, None, DATE_FMT, None),
    ("agent", "Code agent", 9, True, None, "@", "Code court de l'agent qui a réalisé le contrôle (ex. T1, T2) – pas de nom."),
    ("montant", "Redevance (€)", 10, True, None, '#,##0.00 "€"', "Montant facturé pour ce contrôle."),
    ("dfact", "Date de facturation", 12, True, None, DATE_FMT, None),
    ("obs", "Observations", 45, True, None, None, None),
    ("statut", "Statut du contrôle", 16, False, None, None, None),
]
LI, LC = letters(inst_cols), letters(ctrl_cols)
CT = "Contrôles"
def CR(k, start=2):  # plage d'une colonne de Contrôles
    x = LC[k]; return f"{CT}!${x}${start}:${x}${N_CTRL + 1}"
def IR(k):           # plage d'une colonne d'Installations
    x = LI[k]; return f"Installations!${x}$2:${x}${N_INST + 1}"

def write_header(ws, cols):
    for j, (k, h, w, inp, lst, fmt, com) in enumerate(cols, 1):
        c = ws.cell(1, j, h); c.font = f_head; c.fill = fill_in_head if inp else fill_calc_head
        c.alignment = center; c.border = border
        if com:
            c.comment = Comment(com, "Modèle V4")
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[1].height = 45

def fill_rows(ws, cols, nrows, formulas):
    for i in range(nrows):
        r = 2 + i
        fs = formulas(r)
        for j, (k, h, w, inp, lst, fmt, com) in enumerate(cols, 1):
            c = ws.cell(r, j)
            if not inp:
                c.value = fs[k]
            c.font = f_norm; c.border = border
            c.fill = fill_in if inp else fill_calc
            if fmt:
                c.number_format = fmt

def inst_formulas(r):
    c = {k: f"{v}{r}" for k, v in LI.items()}
    Z, B = f"${LI['zline']}{r}", f"${LI['bline']}{r}"
    full = lambda k: CR(k, start=1)
    last = lambda k: f'IF({Z}="","",IF(INDEX({full(k)},{Z})="","",INDEX({full(k)},{Z})))'
    com = f"MATCH({c['insee']},Communes!$A$2:$A${N_COMM + 1},0)"
    return {
        "commune": f'=IF({c["insee"]}="","",IFERROR(INDEX(Communes!$B$2:$B${N_COMM + 1},{com}),"Code inconnu"))',
        "idu": (f'=IF(OR({c["insee"]}="",{c["section"]}="",{c["numero"]}=""),"",{c["insee"]}&IFERROR(INDEX(Communes!$C$2:$C${N_COMM + 1},{com}),"000")'
                f'&RIGHT("00"&{c["section"]},2)&TEXT({c["numero"]},"0000"))'),
        "nb": f'=IF({c["id"]}="","",COUNTIFS({CR("inst")},{c["id"]},{CR("res")},"<>"))',
        "dlast": "=" + last("dreal"),
        "rlast": "=" + last("res"),
        "clast": "=" + last("classe"),
        "limite": "=" + last("limite"),
        "prochain": "=" + last("prochain"),
        "statut": f'=IF({c["id"]}="","",IF({c["nb"]}=0,"Non contrôlée",{c["rlast"]}))',
        "prog": f'=IF({c["id"]}="","",IF(COUNTIFS({CR("inst")},{c["id"]},{CR("statut")},"Programmé")>0,"Oui",""))',
        "alerte": (f'=IF({c["id"]}="","",IF(AND({c["limite"]}<>"",N({c["limite"]})<TODAY()),"Travaux hors délai",'
                   f'IF(AND({c["prochain"]}<>"",N({c["prochain"]})<TODAY()),"Contrôle à refaire",'
                   f'IF(AND({c["nb"]}>0,{c["dlast"]}=""),"Date de contrôle à compléter",""))))'),
        "zline": f'=IF(OR({c["id"]}="",N({c["nb"]})=0),"",SUMPRODUCT(MAX(({CR("inst")}={c["id"]})*({CR("res")}<>"")*ROW({CR("inst")}))))',
        "bline": (f'=IF(OR({c["id"]}="",N({c["nb"]})=0),"",SUMPRODUCT(MAX(({CR("inst")}={c["id"]})*({CR("res")}<>"")'
                  f'*({CR("dreal")}<>"")*({CR("dreal")}<=BILAN_FIN)*ROW({CR("inst")}))))'),
        "bstatut": (f'=IF({c["id"]}="","",IF(N({B})=0,"Non contrôlée",IF(INDEX({full("res")},{B})="Conforme","Conforme",'
                    f'IF(LEFT(INDEX({full("classe")},{B}),1)="1","Non conforme – classe 1",'
                    f'IF(LEFT(INDEX({full("classe")},{B}),1)="2","Non conforme – classe 2","Non conforme – à préciser")))))'),
    }

ws = ws_in
write_header(ws, inst_cols)
fill_rows(ws, inst_cols, N_INST, inst_formulas)
for i, d in enumerate(installations):
    r = 2 + i
    vals = {"id": d["id"], "insee": INSEE, "num": d["num"], "voie": d["voie"], "section": d["section"], "numero": d["numero"],
            "autres": d["autres"] or None, "cat": d["cat"], "occ": d["occ"], "bati": "Oui",
            "lon": d["lon"], "lat": d["lat"], "obs": d["obs"] or None}
    for k, v in vals.items():
        ws[f"{LI[k]}{r}"] = v
ws.freeze_panes = "C2"
ws.auto_filter.ref = f"A1:{get_column_letter(len(inst_cols))}{N_INST + 1}"

# ----- Contrôles -----
IA = IR("id")
def ctrl_formulas(r):
    c = {k: f"{v}{r}" for k, v in LC.items()}
    m = f"MATCH({c['inst']},{IA},0)"
    return {
        "insee": f'=IF({c["inst"]}="","",IFERROR(INDEX({IR("insee")},{m}),""))',
        "commune": f'=IF({c["inst"]}="","",IFERROR(INDEX({IR("commune")},{m}),"ID inconnu"))',
        "adresse": f'=IF({c["inst"]}="","",IFERROR(TRIM(INDEX({IR("num")},{m})&" "&INDEX({IR("voie")},{m})),""))',
        "limite": (f'=IF(OR({c["dreal"]}="",{c["res"]}<>"Non conforme"),"",IF({c["type"]}="Vente immobilière",EDATE({c["dreal"]},12*P_DELAI_VENTE),'
                   f'IF(LEFT({c["classe"]},1)="1",EDATE({c["dreal"]},12*P_DELAI_CLASSE1),"")))'),
        "prochain": f'=IF({c["dreal"]}="","",EDATE({c["dreal"]},12*P_PERIODICITE))',
        "statut": (f'=IF({c["inst"]}="","",IF({c["res"]}<>"","Réalisé",IF({c["dreal"]}<>"","Résultat à saisir",'
                   f'IF({c["dprog"]}<>"","Programmé","À programmer"))))'),
    }
ws = ws_ct
write_header(ws, ctrl_cols)
fill_rows(ws, ctrl_cols, N_CTRL, ctrl_formulas)
for i, d in enumerate(controles):
    r = 2 + i
    vals = {"id": f"C-{i + 1:06d}", "inst": d["iid"], "type": "Fonctionnement et entretien (périodique)",
            "res": d["res"], "motif": d["motif"] or None, "classe": d["classe"] or None, "obs": d["obs"]}
    for k, v in vals.items():
        ws[f"{LC[k]}{r}"] = v
ws.freeze_panes = "C2"
ws.auto_filter.ref = f"A1:{get_column_letter(len(ctrl_cols))}{N_CTRL + 1}"

# ----- validations -----
def add_dv(ws, formula, rng):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True)
    dv.error = "Valeur hors liste. Choisissez dans le menu déroulant ou complétez l'onglet Listes et paramètres."
    dv.errorTitle = "Valeur non autorisée"; dv.showErrorMessage = True
    ws.add_data_validation(dv); dv.add(rng)

for sheet, cols, nrows in ((ws_in, inst_cols, N_INST), (ws_ct, ctrl_cols, N_CTRL)):
    for j, (k, h, w, inp, lst, fmt, com) in enumerate(cols, 1):
        if not lst:
            continue
        col = get_column_letter(j)
        f = {"communes": f"Communes!$A$2:$A${N_COMM + 1}", "installations": IA}.get(lst) or list_ranges[lst]
        add_dv(sheet, f"={f}", f"{col}2:{col}{nrows + 1}")
dv = DataValidation(type="date", operator="between", formula1="DATE(1990,1,1)", formula2="DATE(2100,12,31)", allow_blank=True)
dv.error = "Saisir une date (jj/mm/aaaa)."; dv.showErrorMessage = True
ws_ct.add_data_validation(dv)
for k in ("ddem", "dprog", "dreal", "denvoi", "dfact"):
    dv.add(f"{LC[k]}2:{LC[k]}{N_CTRL + 1}")
dvn = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
dvn.error = "Saisir un nombre positif."; dvn.showErrorMessage = True
ws_ct.add_data_validation(dvn); dvn.add(f"{LC['montant']}2:{LC['montant']}{N_CTRL + 1}")
dvi = DataValidation(type="whole", operator="between", formula1="0", formula2="500", allow_blank=True)
dvi.error = "Saisir un nombre entier."; dvi.showErrorMessage = True
ws_in.add_data_validation(dvi)
for k in ("hab", "eh"):
    dvi.add(f"{LI[k]}2:{LI[k]}{N_INST + 1}")

# ----- mises en forme conditionnelles -----
green = PatternFill("solid", fgColor="C6EFCE"); red = PatternFill("solid", fgColor="FFC7CE")
orange = PatternFill("solid", fgColor="FFEB9C"); grey = PatternFill("solid", fgColor="D9D9D9")
def cf(ws, L, key, n, formula, fill):
    x = L[key]
    ws.conditional_formatting.add(f"{x}2:{x}{n + 1}", FormulaRule(formula=[formula.format(**{k: f"${v}2" for k, v in L.items()})], fill=fill))
for key in ("statut", "bstatut"):
    cf(ws_in, LI, key, N_INST, '{%s}="Conforme"' % key, green)
    cf(ws_in, LI, key, N_INST, 'LEFT({%s},12)="Non conforme"' % key, red)
    cf(ws_in, LI, key, N_INST, '{%s}="Non contrôlée"' % key, grey)
cf(ws_in, LI, "alerte", N_INST, '{alerte}<>""', orange)
cf(ws_in, LI, "idu", N_INST, 'AND({insee}<>"",{idu}="",{id}<>"")', orange)
cf(ws_ct, LC, "res", N_CTRL, '{res}="Conforme"', green)
cf(ws_ct, LC, "res", N_CTRL, '{res}="Non conforme"', red)
cf(ws_ct, LC, "dreal", N_CTRL, 'AND({res}<>"",{dreal}="")', orange)
cf(ws_ct, LC, "classe", N_CTRL, 'AND({res}="Non conforme",{classe}="")', orange)

# ----- Tableau de bord (situation à date) -----
ws = ws_tb
ws["A1"] = "Suivi des contrôles d'assainissement non collectif – tableau de bord"; ws["A1"].font = f_title
ws["A2"] = '="Situation au "&TEXT(TODAY(),"dd/mm/yyyy")&" – pour les chiffres d\'une année passée, voir l\'onglet Bilan annuel"'; ws["A2"].font = f_note
tb_heads = ["Code INSEE", "Commune", "Installations", "Contrôlées", "Non contrôlées", "Conformes",
            "Non conformes", "dont classe 1", "dont classe 2", "Taux de couverture", "Taux de conformité",
            "Contrôles programmés", "Travaux hors délai", "Contrôles à refaire", "Dates à compléter"]
widths = [11, 22, 12, 11, 11, 11, 12, 11, 11, 12, 12, 12, 12, 12, 12]
HR = 4
for j, h in enumerate(tb_heads, 1):
    c = ws.cell(HR, j, h); c.font = f_head; c.fill = fill_calc_head; c.alignment = center; c.border = border
    ws.column_dimensions[get_column_letter(j)].width = widths[j - 1]
ws.row_dimensions[HR].height = 32
IB, IW, IT, IX, IY = IR("insee"), IR("statut"), IR("clast"), IR("prog"), IR("alerte")

def tb_row(r, crit):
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
    for j in list(range(3, 10)) + list(range(12, 16)):
        ws.cell(r, j).number_format = "0"
ws.freeze_panes = f"C{tr + 1}"
nr = tr + N_COMM + 2
ws.cell(nr, 1, "Taux de couverture = installations contrôlées au moins une fois / installations recensées. "
               "Taux de conformité = conformes / contrôlées (statut du dernier contrôle réalisé).").font = f_note

# ----- Bilan annuel -----
ws = ws_bi
ws.sheet_view.showGridLines = False
for col, w in zip("ABCDEFGHIJKLMNOP", [3, 46, 14, 12, 3, 30, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12]):
    ws.column_dimensions[col].width = w
ws["B1"] = "Bilan annuel de l'activité du SPANC"; ws["B1"].font = f_title
ws["B2"] = ("Choisir l'année en C4. Les chiffres de l'année ne comptent que les contrôles qui ont une date de réalisation ; "
            "l'état au 31/12 repose sur le dernier contrôle daté jusqu'à cette date.")
ws["B2"].font = f_note
def lab(r, text, bold=False):
    c = ws.cell(r, 2, text); c.font = f_bold if bold else f_norm; c.border = border; c.alignment = wrap_top
def val(r, formula, fmt="0", col=3, bold=False):
    c = ws.cell(r, col, formula); c.font = f_bold if bold else f_norm; c.border = border
    c.fill = fill_calc; c.number_format = fmt; c.alignment = Alignment(horizontal="right")
    return c
def note(r, text, col=4):
    c = ws.cell(r, col, text); c.font = f_note
def section(r, text):
    c = ws.cell(r, 2, text); c.font = f_sub

lab(4, "Année du bilan", bold=True)
c = ws["C4"]; c.value = 2026; c.font = Font(name=FONT, size=12, bold=True, color="0000FF"); c.fill = PatternFill("solid", fgColor="FFFF00")
c.border = border; c.alignment = Alignment(horizontal="center"); c.number_format = "0"
dvy = DataValidation(type="whole", operator="between", formula1="2000", formula2="2100", allow_blank=False)
dvy.error = "Saisir une année (ex. 2026)."; dvy.showErrorMessage = True
ws.add_data_validation(dvy); dvy.add("C4")
note(4, "← à saisir")
lab(5, "Du"); val(5, "=DATE($C$4,1,1)", DATE_FMT)
lab(6, "Au"); val(6, "=DATE($C$4,12,31)", DATE_FMT)
wb.defined_names["BILAN_DEBUT"] = DefinedName("BILAN_DEBUT", attr_text="'Bilan annuel'!$C$5")
wb.defined_names["BILAN_FIN"] = DefinedName("BILAN_FIN", attr_text="'Bilan annuel'!$C$6")

Cdr, Cres, Ctyp, Ccl = CR("dreal"), CR("res"), CR("type"), CR("classe")
Cden, Cdem, Cmt, Cdf, Cins = CR("denvoi"), CR("ddem"), CR("montant"), CR("dfact"), CR("insee")
Cinst = CR("inst")
YR = f'{Cdr},">="&BILAN_DEBUT,{Cdr},"<="&BILAN_FIN,{Cres},"<>"'      # contrôles réalisés dans l'année
def in_year(rng): return f"({rng}>=BILAN_DEBUT)*({rng}<=BILAN_FIN)*({rng}<>\"\")"

r = 8
section(r, "1. Activité de l'année"); r += 1
types = LISTES["Type de contrôle"]
act = [("Contrôles réalisés dans l'année", f"=COUNTIFS({YR})", "0", True, None)]
for t in types:
    act.append((f"   dont {t}", f'=COUNTIFS({YR},{Ctyp},"{t}")', "0", False, None))
act += [
    ("Résultat : conformes", f'=COUNTIFS({YR},{Cres},"Conforme")', "0", False, None),
    ("Résultat : non conformes – classe 1", f'=COUNTIFS({YR},{Cres},"Non conforme",{Ccl},"1*")', "0", False, None),
    ("Résultat : non conformes – classe 2", f'=COUNTIFS({YR},{Cres},"Non conforme",{Ccl},"2*")', "0", False, None),
    ("Résultat : non conformes – classement à préciser", f'=COUNTIFS({YR},{Cres},"Non conforme")-C{{nc1}}-C{{nc2}}', "0", False, None),
    ("Réhabilitations achevées (bonne exécution conforme)", f'=COUNTIFS({YR},{Ctyp},"Bonne exécution (réalisation)",{Cres},"Conforme")', "0", False,
     "Installations mises en conformité dans l'année."),
    ("Rapports / courriers envoyés dans l'année", f"=SUMPRODUCT({in_year(Cden)})", "0", False, None),
    ("Délai moyen visite → envoi du rapport (jours)",
     f'=IFERROR(SUMPRODUCT({in_year(Cdr)}*({Cden}<>"")*({Cden}-{Cdr}))/SUMPRODUCT({in_year(Cdr)}*({Cden}<>"")),"–")', "0", False,
     "Contrôles réalisés dans l'année dont le rapport est envoyé."),
    ("Délai moyen demande → visite (jours)",
     f'=IFERROR(SUMPRODUCT({in_year(Cdr)}*({Cdem}<>"")*({Cdr}-{Cdem}))/SUMPRODUCT({in_year(Cdr)}*({Cdem}<>"")),"–")', "0", False,
     "Contrôles réalisés dans l'année avec une date de demande (ventes, conception…)."),
    ("Redevances facturées dans l'année (€)", f'=SUMIFS({Cmt},{Cdf},">="&BILAN_DEBUT,{Cdf},"<="&BILAN_FIN)', '#,##0 "€"', False, None),
    ("Contrôles avec résultat mais sans date (non comptés)", f'=COUNTIFS({Cres},"<>",{Cdr},"")', "0", False,
     "À compléter dans l'onglet Contrôles : ces contrôles ne sont rattachés à aucune année."),
]
rows_act = {}
for label, f, fmt, bold, nt in act:
    rows_act[label] = r
    r += 1
nc1 = rows_act["Résultat : non conformes – classe 1"]; nc2 = rows_act["Résultat : non conformes – classe 2"]
for label, f, fmt, bold, nt in act:
    rr = rows_act[label]
    lab(rr, label, bold); val(rr, f.replace("{nc1}", str(nc1)).replace("{nc2}", str(nc2)), fmt, bold=bold)
    if nt:
        note(rr, nt)
wn = rows_act["Contrôles avec résultat mais sans date (non comptés)"]
ws.conditional_formatting.add(f"C{wn}", FormulaRule(formula=[f"$C${wn}>0"], fill=orange))

r += 1
section(r, "2. État du parc au 31 décembre"); r += 1
BS, IB_, HAB = IR("bstatut"), IR("insee"), IR("hab")
etat_start = r
etat = [
    ("Installations recensées", f'=COUNTIFS({IB_},"?*")', "0", True,
     "Nombre actuel : le fichier ne date pas l'entrée des installations dans le parc."),
    ("Installations contrôlées au moins une fois au 31/12", f'=COUNTIFS({IB_},"?*",{BS},"<>Non contrôlée")', "0", False, None),
    ("Taux de couverture", f"=IF(C{r}=0,\"–\",C{r + 1}/C{r})", "0.0%", False, None),
    ("Conformes", f'=COUNTIFS({IB_},"?*",{BS},"Conforme")', "0", False, None),
    ("Non conformes – classe 1", f'=COUNTIFS({IB_},"?*",{BS},"Non conforme – classe 1")', "0", False, None),
    ("Non conformes – classe 2", f'=COUNTIFS({IB_},"?*",{BS},"Non conforme – classe 2")', "0", False, None),
    ("Non conformes – classement à préciser", f'=COUNTIFS({IB_},"?*",{BS},"Non conforme – à préciser")', "0", False, None),
]
for label, f, fmt, bold, nt in etat:
    lab(r, label, bold); val(r, f, fmt, bold=bold)
    if nt:
        note(r, nt)
    r += 1
R_RECENS, R_CTRL = etat_start, etat_start + 1
R_OK, R_NC1, R_NC2, R_NCX = etat_start + 3, etat_start + 4, etat_start + 5, etat_start + 6

r += 1
section(r, "3. Indicateurs du RPQS (rapport sur le prix et la qualité du service)"); r += 1
note(r, "Définitions reprises de l'arrêté du 2 mai 2007 modifié (indicateurs SISPEA) – à vérifier avec les fiches officielles avant la première déclaration.", col=2)
r += 1
lab(r, "D301.0 – Nombre d'habitants desservis par le SPANC (estimation)", True)
val(r, f"=SUM({HAB})", "#,##0", bold=True)
note(r, f'=COUNTIFS({IB_},"?*",{HAB},"")&" installation(s) sans estimation du nombre d\'habitants"')
r += 1
lab(r, "P301.3 – Taux de conformité des dispositifs d'ANC", True)
val(r, f'=IF(C{R_CTRL}=0,"–",(C{R_OK}+C{R_NC2})/C{R_CTRL})', "0.0%", bold=True)
note(r, "(conformes + non conformes sans danger, c.-à-d. classe 2) / installations contrôlées depuis la création du service, au 31/12.")
r += 1
R_D302 = r
lab(r, "D302.0 – Indice de mise en œuvre de l'ANC (0 à 140)", True)
r += 1
comp = [
    ("A", "Délimitation des zones d'assainissement non collectif par délibération", 20),
    ("A", "Application d'un règlement du SPANC approuvé par délibération", 20),
    ("A", "Vérification de la conception et de l'exécution des installations réalisées ou réhabilitées depuis moins de 8 ans", 30),
    ("A", "Diagnostic de bon fonctionnement et d'entretien des autres installations", 30),
    ("B", "Service capable d'assurer, à la demande du propriétaire, l'entretien des installations", 10),
    ("B", "Service capable d'assurer, à la demande du propriétaire, les travaux de réalisation et de réhabilitation", 20),
    ("B", "Service capable d'assurer, à la demande du propriétaire, le traitement des matières de vidange", 10),
]
hdr = [(2, "Élément (partie A obligatoire, partie B facultative)"), (3, "Mis en œuvre ?"), (4, "Points")]
for col, h in hdr:
    c = ws.cell(r, col, h); c.font = f_head; c.fill = fill_calc_head; c.alignment = center; c.border = border
r += 1
first = r
dvo = DataValidation(type="list", formula1=f"={list_ranges['Oui / Non']}", allow_blank=True)
ws.add_data_validation(dvo)
for part, label, pts in comp:
    lab(r, f"{part} – {label}")
    c = ws.cell(r, 3); c.font = Font(name=FONT, size=10, color="0000FF"); c.fill = fill_in; c.border = border
    c.alignment = Alignment(horizontal="center"); dvo.add(f"C{r}")
    val(r, f'=IF(C{r}="Oui",{pts},0)', "0", col=4)
    r += 1
lastA, firstB, last = first + 3, first + 4, r - 1
lab(r, "Indice D302.0", True)
val(r, f"=SUM(D{first}:D{lastA})+IF(SUM(D{first}:D{lastA})=100,SUM(D{firstB}:D{last}),0)", "0", col=4, bold=True)
note(r, "La partie B n'est comptée que si la partie A atteint 100 points.", col=5)
val(R_D302, f"=D{r}", "0", bold=True)
r += 2

section(r, "4. Répartition mensuelle de l'année"); r += 1
mr = r
for j, h in enumerate(["Mois", "Contrôles réalisés", "Rapports envoyés"]):
    c = ws.cell(mr, 2 + j, h); c.font = f_head; c.fill = fill_calc_head; c.alignment = center; c.border = border
mois = ["Janvier", "Février", "Mars", "Avril", "Mai", "Juin", "Juillet", "Août", "Septembre", "Octobre", "Novembre", "Décembre"]
for m in range(12):
    rr = mr + 1 + m
    d0, d1 = f"DATE($C$4,{m + 1},1)", f"DATE($C$4,{m + 2},1)"
    lab(rr, mois[m])
    val(rr, f'=COUNTIFS({Cdr},">="&{d0},{Cdr},"<"&{d1},{Cres},"<>")', col=3)
    val(rr, f'=COUNTIFS({Cden},">="&{d0},{Cden},"<"&{d1})', col=4)
lab(mr + 13, "Total", True)
val(mr + 13, f"=SUM(C{mr + 1}:C{mr + 12})", col=3, bold=True)
val(mr + 13, f"=SUM(D{mr + 1}:D{mr + 12})", col=4, bold=True)
r = mr + 15

section(r, "5. Détail par commune"); r += 1
ch = ["Code INSEE", "Commune", "Installations", "Contrôlées au 31/12", "Couverture", "Contrôles dans l'année",
      "Conformes (année)", "Non conformes (année)", "Réhabilitations (année)", "Conformes au 31/12",
      "NC classe 1 au 31/12", "NC classe 2 au 31/12", "P301.3", "Habitants (estim.)"]
for j, h in enumerate(ch):
    col = 2 + j
    c = ws.cell(r, col, h); c.font = f_head; c.fill = fill_calc_head; c.alignment = center; c.border = border
ws.row_dimensions[r].height = 42
r += 1
for i in range(N_COMM):
    rr = r + i
    ins = f"$B{rr}"
    f = {
        2: f'=IF(Communes!A{2 + i}="","",Communes!A{2 + i})',
        3: f'=IF(B{rr}="","",Communes!B{2 + i})',
        4: f'=IF({ins}="","",COUNTIFS({IB_},{ins}))',
        5: f'=IF({ins}="","",COUNTIFS({IB_},{ins},{BS},"<>Non contrôlée"))',
        6: f'=IF(OR({ins}="",N(D{rr})=0),"",E{rr}/D{rr})',
        7: f'=IF({ins}="","",COUNTIFS({YR},{Cins},{ins}))',
        8: f'=IF({ins}="","",COUNTIFS({YR},{Cins},{ins},{Cres},"Conforme"))',
        9: f'=IF({ins}="","",COUNTIFS({YR},{Cins},{ins},{Cres},"Non conforme"))',
        10: f'=IF({ins}="","",COUNTIFS({YR},{Cins},{ins},{Ctyp},"Bonne exécution (réalisation)",{Cres},"Conforme"))',
        11: f'=IF({ins}="","",COUNTIFS({IB_},{ins},{BS},"Conforme"))',
        12: f'=IF({ins}="","",COUNTIFS({IB_},{ins},{BS},"Non conforme – classe 1"))',
        13: f'=IF({ins}="","",COUNTIFS({IB_},{ins},{BS},"Non conforme – classe 2"))',
        14: f'=IF(OR({ins}="",N(E{rr})=0),"",(K{rr}+M{rr})/E{rr})',
        15: f'=IF({ins}="","",SUMIFS({HAB},{IB_},{ins}))',
    }
    for col, fm in f.items():
        c = ws.cell(rr, col, fm); c.font = f_norm; c.border = border
        c.number_format = "0.0%" if col in (6, 14) else ("@" if col in (2, 3) else "0")
ws.freeze_panes = "A7"

# ----- Lisez-moi -----
ws = ws_lm
ws.column_dimensions["A"].width = 3; ws.column_dimensions["B"].width = 28; ws.column_dimensions["C"].width = 95
lines = [
    ("t", "Suivi des contrôles d'assainissement non collectif (ANC) – modèle V4"),
    ("n", "Version restructurée de « Liste contrôles Rumesnil V3 ». Conçue pour plusieurs communes et pour alimenter un futur outil cartographique."),
    ("", ""),
    ("s", "Organisation du classeur"),
    ("r", "Tableau de bord", "Situation à date (aujourd'hui), par commune et pour tout le territoire. Entièrement calculé : rien à saisir."),
    ("r", "Bilan annuel", "Bilan d'une année au choix (cellule C4) : activité de l'année, état du parc au 31/12, indicateurs du RPQS (D301.0, P301.3, D302.0), répartition mensuelle, détail par commune. Seules la cellule de l'année et les réponses Oui/Non du D302.0 sont à saisir."),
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
    ("r", "9.", "Pour que l'activité compte dans le bilan : date de réalisation (obligatoire), date d'envoi du rapport, et si possible date de la demande, code agent, redevance et date de facturation."),
    ("r", "10.", "Une réhabilitation se suit par les contrôles : contrôle de conception, puis contrôle de bonne exécution. Une bonne exécution « Conforme » compte comme mise en conformité."),
    ("", ""),
    ("s", "Clôture annuelle (en janvier)"),
    ("r", "1.", "Compléter les données de l'année écoulée (dates, rapports, redevances). Le bilan signale les contrôles sans date."),
    ("r", "2.", "Dans Bilan annuel, saisir l'année écoulée en C4 et renseigner les éléments du D302.0."),
    ("r", "3.", "Figer le bilan : clic droit sur l'onglet Bilan annuel > Déplacer ou copier > Créer une copie, renommer la copie « Bilan AAAA (figé) », puis tout sélectionner > Copier > Collage spécial > Valeurs. Les chiffres présentés aux élus ne bougeront plus."),
    ("r", "4.", "Préparer la campagne de l'année : filtrer Installations sur « Prochain contrôle » et « Non contrôlée », puis saisir les contrôles programmés."),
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
    ("r", "Indicateurs RPQS", "Définitions de D301.0, P301.3 et D302.0 reprises de l'arrêté du 2 mai 2007 modifié : à vérifier avec les fiches SISPEA avant la première déclaration."),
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
ws_bi.sheet_properties.tabColor = "1F4E78"
ws_li.sheet_properties.tabColor = "7F7F7F"
ws_co.sheet_properties.tabColor = "7F7F7F"
wb.active = 0
wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print("installations", len(installations), "controles", len(controles))
