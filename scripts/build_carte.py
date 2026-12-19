"""Injecte les données extraites du modèle V4 dans le gabarit de la carte.
Usage : python build_carte.py carte_template.html v4.json "Carte suivi contrôles ANC.html"
"""
import sys, json
t = open(sys.argv[1], encoding="utf-8").read()
d = json.dumps(json.load(open(sys.argv[2], encoding="utf-8")), ensure_ascii=False).replace("</", "<\\/")
assert t.count("/*__DATA__*/null") == 1
open(sys.argv[3], "w", encoding="utf-8").write(t.replace("/*__DATA__*/null", d))
