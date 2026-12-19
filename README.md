# Suivi des contrôles ANC (SPANC)

Outil de suivi des contrôles d'assainissement non collectif, parcelle par parcelle, à l'échelle du territoire.
Démarré le 17/12/2026 à partir du fichier « Liste contrôles Rumesnil V3.xlsx » transmis par le service assainissement.

## Contenu

| Fichier | Rôle |
|---|---|
| `Suivi contrôles ANC - modèle V4.xlsx` | Classeur de référence (source des données). Onglets : Lisez-moi, Tableau de bord (situation à date), Bilan annuel, Installations, Contrôles, Communes, Listes et paramètres. |
| `index.html` | Outil cartographique autonome (Leaflet, fond OpenFreeMap Positron, ortho et cadastre IGN). Deux onglets : **Carte** (statut actuel par installation) et **Statistiques** (bilan d'une année au choix, état au 31/12, P301.3, D301.0, évolution pluriannuelle, détail par commune, export CSV). Données intégrées à la génération ; import d'un V4 à jour par glisser-déposer. |
| `scripts/build_v4.py` | Construit le V4 à partir du V3 + parcelles du cadastre Etalab (`python -I build_v4.py <V3.xlsx> <cadastre-14550-parcelles.json.gz> <sortie.xlsx>`). |
| `scripts/extract.py` | Extrait les colonnes saisies du V4 en JSON (`python -I extract.py <V4.xlsx> v4.json`). |
| `scripts/carte_template.html` | Code source de la carte (le JSON est injecté à la place de `/*__DATA__*/null`). |
| `scripts/build_carte.py` | Injecte le JSON dans le gabarit (`python -I build_carte.py carte_template.html v4.json index.html`). |

## Choix structurants

- **Deux tables** : une ligne par installation, une ligne par contrôle (historique conservé). Pas de cellules fusionnées.
- **Identifiants** : installation = `INSEE-0001` ; parcelle = IDU cadastral 14 caractères (INSEE + préfixe + section sur 2 + numéro sur 4).
- **Dernier contrôle** = dernière ligne de l'onglet Contrôles ayant un résultat pour l'installation (même règle dans Excel et dans la carte).
- **Calculs** : prochain contrôle = date + périodicité (10 ans) ; limite travaux = +4 ans si classe 1, +1 an si vente. Paramètres dans l'onglet « Listes et paramètres ».
- **Données personnelles** : aucun nom ni adresse de propriétaire ; seulement catégorie de propriétaire et occupation. La carte n'est pas publiée en ligne.
- **Colonnes par clé** dans `build_v4.py` : les formules désignent les colonnes par une clé (`LI['statut']`, `LC['dreal']`…), pas par leur lettre. On peut insérer une colonne dans `inst_cols` / `ctrl_cols` sans réécrire les formules.
- **Bilan annuel** : année en `'Bilan annuel'!C4` (noms `BILAN_DEBUT` / `BILAN_FIN`). Activité = contrôles avec résultat **et** date de réalisation dans l'année ; état au 31/12 = dernier contrôle daté ≤ 31/12 (colonnes techniques `Statut au 31/12` et `Ligne dernier contrôle au 31/12` dans Installations).
- **Indicateurs RPQS** : D301.0 = somme des habitants estimés ; P301.3 = (conformes + NC classe 2) / contrôlées au 31/12 ; D302.0 = barème 20/20/30/30 (A) + 10/20/10 (B, compté seulement si A = 100). Définitions à vérifier avec les fiches SISPEA.
- **Réhabilitation** : pas de colonne dédiée, elle se lit dans les contrôles (bonne exécution « Conforme »).
- **Cadastre dans la carte** : géométries chargées à la volée via API Carto IGN (`apicarto.ign.fr/api/cadastre/parcelle?code_insee=…`), donc multi-communes sans modification.

## Points en attente de validation par le service

1. Signification des mentions (1) / (2) des motifs (interprété : 1 = danger sanitaire / risque environnemental, 2 = non-conformité sans danger).
2. Périodicité réelle du règlement de service SPANC.
3. Dates exactes des 10 contrôles repris de la V3 (sans elles, le bilan annuel les exclut).
4. Adresses : doublon possible au 1418 Route de Druval (A0034 / A0143), 6 n° de voie manquants, 5 voies absentes de la BAN.
5. Installation du 72 Route de Repentigny sur B0092 + B0091 (cellules fusionnées en V3).
6. Définitions des indicateurs RPQS (D301.0, P301.3, D302.0) et estimation du nombre d'habitants par installation.

## Historique

- 17/12/2026 – V4 : restructuration de la V3 (installations / contrôles), carte interactive.
- 19/12/2026 – Volet statistiques : colonnes Nb habitants, Capacité (EH), Zone à enjeu (Installations) ; Date de la demande, Code agent, Redevance, Date de facturation, Code INSEE calculé (Contrôles) ; onglet Bilan annuel ; procédure de clôture annuelle dans le Lisez-moi. Testé sur des contrôles fictifs 2025-2026 (chiffres vérifiés à la main). La carte lit le nouveau format sans modification.

- 19/12/2026 – Onglet Statistiques dans la carte : mêmes règles que l'onglet Bilan annuel (chiffres 2025 et 2026 identiques à Excel sur le jeu de test). Les nouvelles colonnes sont facultatives à la lecture (les anciens fichiers V4 restent lisibles).

## Mettre à jour la carte en ligne

`index.html` embarque les données au moment de sa génération. Après modification du classeur :

```
python -I scripts/extract.py "Suivi contrôles ANC - modèle V4.xlsx" v4.json
python -I scripts/build_carte.py scripts/carte_template.html v4.json index.html
```

puis commit + push (ne pas committer `v4.json`). Sans régénération, on peut aussi glisser le classeur à jour sur la page : les chiffres sont recalculés dans le navigateur, sans rien envoyer.

## Pistes suivantes

- Saisie depuis la carte (programmer un contrôle, saisir un résultat) : nécessite une base partagée plutôt qu'un fichier Excel.
- Intégration des autres communes du territoire dans l'onglet Communes puis Installations.
- Non testé : boutons d'export dans le navigateur, affichage mobile.
