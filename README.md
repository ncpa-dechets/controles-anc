# Suivi des contrôles ANC (SPANC)

Outil de suivi des contrôles d'assainissement non collectif, parcelle par parcelle, à l'échelle du territoire.
Démarré le 17/12/2026 à partir du fichier « Liste contrôles Rumesnil V3.xlsx » transmis par le service assainissement.

## Contenu

| Fichier | Rôle |
|---|---|
| `Suivi contrôles ANC - modèle V4.xlsx` | Classeur de référence (source des données). Onglets : Lisez-moi, Tableau de bord, Installations, Contrôles, Communes, Listes et paramètres. |
| `Carte suivi contrôles ANC.html` | Outil cartographique autonome (Leaflet, fond OpenFreeMap Positron, ortho et cadastre IGN). Données de Rumesnil intégrées ; import d'un V4 à jour par glisser-déposer. |
| `scripts/build_v4.py` | Construit le V4 à partir du V3 + parcelles du cadastre Etalab (`python -I build_v4.py <V3.xlsx> <cadastre-14550-parcelles.json.gz> <sortie.xlsx>`). |
| `scripts/extract.py` | Extrait les colonnes saisies du V4 en JSON (`python -I extract.py <V4.xlsx> v4.json`). |
| `scripts/carte_template.html` | Code source de la carte (le JSON est injecté à la place de `/*__DATA__*/null`). |
| `scripts/build_carte.py` | Injecte le JSON dans le gabarit (`python -I build_carte.py carte_template.html v4.json "Carte suivi contrôles ANC.html"`). |

## Choix structurants

- **Deux tables** : une ligne par installation, une ligne par contrôle (historique conservé). Pas de cellules fusionnées.
- **Identifiants** : installation = `INSEE-0001` ; parcelle = IDU cadastral 14 caractères (INSEE + préfixe + section sur 2 + numéro sur 4).
- **Dernier contrôle** = dernière ligne de l'onglet Contrôles ayant un résultat pour l'installation (même règle dans Excel et dans la carte).
- **Calculs** : prochain contrôle = date + périodicité (10 ans) ; limite travaux = +4 ans si classe 1, +1 an si vente. Paramètres dans l'onglet « Listes et paramètres ».
- **Données personnelles** : aucun nom ni adresse de propriétaire ; seulement catégorie de propriétaire et occupation. La carte n'est pas publiée en ligne.
- **Cadastre dans la carte** : géométries chargées à la volée via API Carto IGN (`apicarto.ign.fr/api/cadastre/parcelle?code_insee=…`), donc multi-communes sans modification.

## Points en attente de validation par le service

1. Signification des mentions (1) / (2) des motifs (interprété : 1 = danger sanitaire / risque environnemental, 2 = non-conformité sans danger).
2. Périodicité réelle du règlement de service SPANC.
3. Dates exactes des 10 contrôles repris de la V3.
4. Adresses : doublon possible au 1418 Route de Druval (A0034 / A0143), 6 n° de voie manquants, 5 voies absentes de la BAN.
5. Installation du 72 Route de Repentigny sur B0092 + B0091 (cellules fusionnées en V3).

## Pistes suivantes

- Saisie depuis la carte (programmer un contrôle, saisir un résultat) : nécessite une base partagée plutôt qu'un fichier Excel.
- Intégration des autres communes du territoire dans l'onglet Communes puis Installations.
- Non testé : boutons d'export dans le navigateur, affichage mobile.
