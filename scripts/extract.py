import sys, json, openpyxl, datetime as dt
wb = openpyxl.load_workbook(sys.argv[1])
def rows(ws, cols):
    hdr = [c.value for c in ws[1]]
    out = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r[0] in (None, ""): continue
        d = {}
        for k, h in cols.items():
            v = r[hdr.index(h)]
            if isinstance(v, (dt.date, dt.datetime)): v = v.strftime("%Y-%m-%d")
            d[k] = v
        out.append(d)
    return out
data = {
 "communes": rows(wb["Communes"], {"insee":"Code INSEE","nom":"Commune","prefixe":"Préfixe cadastral"}),
 "installations": rows(wb["Installations"], {"id":"ID installation","insee":"Code INSEE","num":"N° voie","voie":"Voie","section":"Section","numero":"N° parcelle","autres":"Autres parcelles","cat":"Catégorie propriétaire","occ":"Occupation","bati":"Bâti","filiere":"Type de filière","hab":"Nb habitants (estimation)","eh":"Capacité (EH)","enjeu":"Zone à enjeu","lon":"Longitude","lat":"Latitude","obs":"Observations"}),
 "controles": rows(wb["Contrôles"], {"id":"ID contrôle","inst":"ID installation","type":"Type de contrôle","ddem":"Date de la demande","dprog":"Date programmée","dreal":"Date de réalisation","res":"Résultat","motif":"Motif de non-conformité","classe":"Classement","denvoi":"Date envoi rapport / courrier","agent":"Code agent","montant":"Redevance (€)","dfact":"Date de facturation","obs":"Observations"}),
 "params": {"perio": 10, "delai1": 4, "delaiVente": 1},
 "source": "Suivi contrôles ANC - modèle V4.xlsx",
}
json.dump(data, open(sys.argv[2], "w", encoding="utf-8"), ensure_ascii=False)
print(len(data["installations"]), len(data["controles"]), len(data["communes"]))
