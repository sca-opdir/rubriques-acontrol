# Acontrol · Annexe 8 — version HTML

Application statique bilingue FR/DE, destinée à GitHub Pages. Elle fonctionne dans un navigateur récent, sans Shiny, sans R installé pour la production, sans serveur d'application et sans CDN. Les données de démonstration intégrées sont **entièrement fictives et non réglementaires**.

## 1. Tester

Décompressez l'archive. Ouvrez `index.html` dans Chrome, Edge ou Firefox récent. La démonstration contient 2023–2026. Vous pouvez tester les deux recherches, les correspondances, le changement d'année/langue, les comparaisons et les exports. Pour consulter les fichiers réellement publiés, passez par HTTP plutôt que par `file://`.

Pour tester la configuration de production en local, dans le dossier de l'application :

```sh
python -m http.server 8000
```

Puis ouvrez `http://localhost:8000/`. La navigation et la consultation sont entièrement côté client. Aucun import local n'est envoyé au serveur.

## 2. Préparer vos référentiels Excel existants

Si vous disposez déjà des quatre fichiers Excel par année (`Excel-Dateien_der_Kontrollrubriken_YYYY_allInOne_v2_out.xlsx`, `all_a8_data_FR_YYYY.xlsx`, `all_a8_data_DE_YYYY.xlsx` et `a8_ac_map_YYYY.xlsx`), utilisez le script `tools/prepare_data.R` :

```sh
Rscript tools/prepare_data.R "C:/chemin/excel_sources" "data"
```

Il détecte les années complètes, conserve les lignes sans manquement et crée les classeurs annuels ainsi que le manifeste. Les comparaisons historiques qui ne sont pas fournies sont calculées automatiquement par l'application. Les chemins peuvent également être définis au début du script pour l'exécution dans RStudio.

### Alternative : migrer des données RData

Le script `tools/export_Rdata.R` est conçu à partir de votre `server.R`. Il lit les structures suivantes :
- `Excel-Dateien_der_Kontrollrubriken_YYYY*_out_srpaCorr.Rdata` (Acontrol, par année) ;
- `annexe8_all_tables_filled&curated_YYYY-YYYY.Rdata` (listes FR/DE puis année) ;
- `a8_ac_map_YYYY-YYYY.Rdata` (liste par année) ;
- `all_diff_data_YYYY_YYYY.Rdata` (facultatif, archives des comparaisons déjà calculées).

Démarrez R une seule fois pour créer les fichiers de référence statiques. Installez les packages s'ils manquent :

```r
install.packages(c("openxlsx", "jsonlite"))
```

Exécutez ensuite depuis le dossier de l'application (adaptez le premier chemin) :

```sh
Rscript tools/export_Rdata.R "C:/ancien-projet-shiny/data" "data"
```

Le script écrit les classeurs pour toutes les années complètes et actualise `data/manifest.json`. Il exporte les comparaisons historiques existantes sans recalcul, dans les deux langues. Il convertit les valeurs en texte pour préserver les identifiants, et remplace les NA par des cellules vides. Il ne modifie jamais les RData sources. En cas de versions contradictoires pour une année, il affiche un avertissement et retient le dernier fichier dans l'ordre lexical : **vérifiez cet avertissement avant publication**.

Les RData sources n'étaient pas transmis avec les scripts R ; l'exportateur a donc été écrit d'après leur structure attendue, mais n'a pas été exécuté sur les véritables fichiers.

## 3. Préparer/maintenir les classeurs Excel manuellement

Utilisez un classeur `acontrol_2026.xlsx` par année. Dans l'onglet « Données & fichiers », un modèle vide et un exemple fictif sont téléchargeables. L'exemple fictif est nommé différemment ; ne le renommez en fichier de production qu'après avoir remplacé l'intégralité de ses données.

Les feuilles et les noms de colonnes suivants doivent être exacts, sur la **première ligne**. Les colonnes supplémentaires sont autorisées.

| Feuille | Colonnes obligatoires |
|---|---|
| Acontrol | ID Rubrik/Rubrique/Rubrica, rub_FR, gp_FR, pc_FR, Manquements possibles, Proposition de mesure, rub_DE, gp_DE, pc_DE, Mögliche Mängel, Vorschlag Massnahme |
| Annexe8_FR | catégorie, chapitre, sous_chapitre, Manquement, item, Réduction/mesure |
| Annexe8_DE | catégorie, chapitre, sous_chapitre, Manquement, item, Réduction/mesure |
| Correspondances | acontrol, annexe8 |

Les six colonnes de l'annexe 8 doivent exister. Seuls la catégorie et le chapitre doivent être renseignés pour chaque ligne ; le sous-chapitre, le manquement, la description et la réduction/mesure peuvent être vides.

**Attention :** utilisez des cellules de type texte pour les codes et les identifiants contenant des zéros initiaux ou des caractères spéciaux : `07.01_2023`, `1.01`, etc. Les intitulés de chapitre et sous-chapitre de l'annexe 8 doivent commencer par le code, suivi d'un espace et du libellé, comme dans la fonction R `getshort()`. Les identifiants Acontrol de la table de correspondance doivent correspondre à la colonne ID Rubrik/Rubrique/Rubrica.

L'application accepte les classeurs .xlsx non chiffrés, au format tabulaire (valeurs simples, texte, chaînes partagées, chaînes inline, valeurs numériques et résultats de formules mis en cache). Elle n'exécute pas les formules. Un format numérique personnalisé (comme 000) n'est pas interprété : les identifiants doivent être stockés comme texte. Les feuilles protégées par mot de passe/chiffrement et les anciens .xls ne sont pas pris en charge.

La page « Données & fichiers » permet d'essayer les nouveaux classeurs localement sans les publier. Ils ne persistent pas au rechargement de la page. L'import d'une première année réelle retire le catalogue de démonstration, afin de ne jamais comparer involontairement des données fictives et réelles. Lors d'un import remplaçant une année, les archives de comparaison qui concernent cette année sont retirées de la session et doivent être réimportées si elles sont toujours valides.

## 4. Ajouter une année

Copiez le fichier dans le dossier `data/`. Modifiez uniquement le manifeste JSON. Exemple (après ajout des quatre classeurs réels) :

```json
{
  "years": [
    {"year": 2023, "file": "data/acontrol_2023.xlsx"},
    {"year": 2024, "file": "data/acontrol_2024.xlsx"},
    {"year": 2025, "file": "data/acontrol_2025.xlsx"},
    {"year": 2026, "file": "data/acontrol_2026.xlsx"}
  ],
  "comparisons": [
    {"from": 2025, "to": 2026, "file": "data/diff_2025_2026.xlsx"}
  ]
}
```

Le manifeste initial vide déclenche le mode de démonstration. Toutes les années listées deviennent automatiquement disponibles dans le menu, la plus récente étant sélectionnée à l'ouverture. Pour 2027, aucun changement HTML/JavaScript n'est nécessaire. Seul l'exercice demandé est chargé ; une fois lu, il est conservé en mémoire pendant la session. Le comparateur charge uniquement les deux années nécessaires. Les tableaux affichent 10 à 100 lignes à la fois (pas de milliers de lignes dans le DOM), et le filtrage s'effectue en mémoire.

Option : pour des classeurs beaucoup plus volumineux, un manifeste peut également référencer un fichier JSON annuel de même schéma interne : objet avec quatre clés, chacune contenant `headers` (liste) et `rows` (liste d'objets). Ce mode évite la décompression XLSX au chargement. Il n'est pas nécessaire pour démarrer.

## 5. Comparaisons entre années

### Archivées (à privilégier pour la continuité)
Si vous disposez des RData `all_diff_data_2025_2026.Rdata`, le script exporte 18 feuilles : les neuf identifiants `new_rub`, `new_gp`, `new_pc`, `del_rub`, `del_gp`, `del_pc`, `diff_rub`, `diff_gp`, `diff_pc`, chacun préfixé par `FR_` ou `DE_`. Les comparaisons archivées ont priorité sur le calcul automatique. Les feuilles vides sont autorisées, avec en-têtes.

### Automatiques (nouvelles comparaisons libres)
Pour les paires d'années sans archive, l'application applique un calcul indicatif :
- Rubrique : identifiant stable. Par défaut, son dernier suffixe de version `_2025` ou `_v3opt` est retiré. Si deux rubriques d'une même année partageraient alors un code, l'application utilise les identifiants complets et affiche un avertissement.
- Groupes et points : clés composées dans la hiérarchie rubrique > groupe > point. Utilisation du premier code structuré du libellé français, ou sinon du libellé complet.
- Rubriques et groupes : détection des changements de libellé ; pour les rubriques, également de l'identifiant versionné.
- Points : détection du changement de libellé, des manquements possibles et des mesures, indépendamment de l'ordre des lignes.

Ajoutez idéalement des colonnes **rub_key**, **gp_key**, **pc_key** dans Acontrol, si vous avez des clés stables officielles (identiques d'une année à l'autre). Ces colonnes priment sur les estimations de codes. La logique historique de calcul des différences n'était pas dans server.R (seuls ses résultats étaient chargés) ; ce calcul n'est donc pas présenté comme strictement équivalent au calcul R. Validez ses résultats sur 2025–2026 avant toute utilisation métier.

## 6. Correspondances

- Acontrol → annexe 8 : sélection des lignes de l'annexe dont le code de chapitre ou de sous-chapitre figure dans la table de correspondance de la rubrique. Les correspondances peuvent couvrir plusieurs catégories, chapitres ou sous-chapitres, sans interrompre la recherche.
- Annexe 8 → Acontrol : priorité à la correspondance exacte du sous-chapitre. En l'absence de celle-ci, recherche au niveau du chapitre parent (signalée). Au niveau chapitre, sont inclus aussi ses sous-chapitres. C'est la logique de votre Shiny.
- Les filtres des tableaux correspondants sont indépendants des filtres du tableau source.
- Les codes de correspondance non résolus sont signalés lors du chargement. Aucune nouvelle correspondance réglementaire n'est inventée.

## 7. Publication sur GitHub Pages

1. Créez un dépôt GitHub, par exemple `rubriques-acontrol`.
2. Copiez **le contenu** du dossier décompressé à la racine du dépôt : `index.html`, `assets/`, `data/` et les autres fichiers.
3. Vérifiez que le manifeste contient les années réelles (et pas les données fictives).
4. Dans les réglages du dépôt, rubrique Pages, sélectionnez le déploiement depuis la branche principale (`main`), dossier racine (`/`).
5. Ouvrez l'adresse fournie par GitHub Pages. Vérifiez une recherche et une correspondance dans les deux langues, puis comparez avec la version Shiny.

Les fichiers statiques servis publiquement peuvent être téléchargés intégralement. Ne publiez que des référentiels dont la diffusion est autorisée, sans données personnelles d'exploitants ni informations confidentielles. La fonctionnalité d'import local ne publie rien et ne doit pas être confondue avec un système de gestion des accès.

## 8. Fichiers du projet

- `index.html` : structure de la page.
- `assets/style.css` : présentation responsive.
- `assets/app.js` : affichage, traduction FR/DE, filtres, pagination, téléchargements.
- `assets/model.js` : règles de validation, correspondances et comparaison.
- `assets/xlsx.js` : lecture/écriture de feuilles tabulaires XLSX sans dépendance externe.
- `assets/demo.js` : exemples fictifs.
- `data/manifest.json` : catalogue des données.
- `tools/prepare_data.R` : préparation des sources Excel annuelles et création du manifeste.
- `tools/export_Rdata.R` : migration facultative des anciennes sources RData.
- `tests/model.test.js` : tests unitaires de la logique.
- `tests/ui.test.js` : test de navigation et filtres avec DOM simulé.

Exécutez les tests indépendants de l’interface réelle avec `node tests/model.test.js` et `node tests/ui.test.js`. Les tests de lecture et écriture Excel ont été réalisés avec des classeurs fictifs, y compris un classeur compressé. Le contrôle visuel dans un véritable navigateur reste à effectuer après déploiement.

Les exports CSV (avec séparateur point-virgule et BOM UTF-8), Excel et copie concernent tous les résultats filtrés, pas seulement la page affichée. **Imprimer / PDF** utilise la boîte d'impression du navigateur (choisissez « Enregistrer au format PDF »). Ce mode conserve les caractères Unicode et les textes longs. L'export des changements crée neuf feuilles pour la langue sélectionnée.

## 9. Contrôles recommandés avant remplacement de Shiny

- Comparer les nombres de lignes Acontrol et Annexe 8 pour chaque année et langue.
- Comparer plusieurs rubriques avec et sans correspondance, y compris un chapitre et un sous-chapitre et le repli au chapitre parent.
- Comparer les 9 tableaux des changements archivés avec Shiny.
- Vérifier les identifiants et les caractères accentués dans les exports.

La démonstration est uniquement un jeu de données technique pour contrôler le comportement de l'application. Ce n'est pas une source réglementaire.
