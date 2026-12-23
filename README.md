# Acontrol · Annexe 8 — version HTML

Application statique bilingue FR/DE, destinée à GitHub Pages. Elle fonctionne dans un navigateur récent, sans Shiny, sans R installé pour la production, sans serveur d'application et sans CDN. Les données de démonstration intégrées sont **entièrement fictives et non réglementaires**.

Mise au point avec l'aide de ChatGPT

## Classeurs Excel pour la mise à jour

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

## Ajouter une année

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

## Correspondances

- Acontrol → annexe 8 : sélection des lignes de l'annexe dont le code de chapitre ou de sous-chapitre figure dans la table de correspondance de la rubrique. Les correspondances peuvent couvrir plusieurs catégories, chapitres ou sous-chapitres, sans interrompre la recherche.
- Annexe 8 → Acontrol : priorité à la correspondance exacte du sous-chapitre. En l'absence de celle-ci, recherche au niveau du chapitre parent (signalée). Au niveau chapitre, sont inclus aussi ses sous-chapitres. C'est la logique de votre Shiny.
- Les filtres des tableaux correspondants sont indépendants des filtres du tableau source.
- Les codes de correspondance non résolus sont signalés lors du chargement. Aucune nouvelle correspondance réglementaire n'est inventée.

## Exports

Les exports CSV (avec séparateur point-virgule et BOM UTF-8), Excel et copie concernent tous les résultats filtrés, pas seulement la page affichée. **Imprimer / PDF** utilise la boîte d'impression du navigateur (choisissez « Enregistrer au format PDF »). Ce mode conserve les caractères Unicode et les textes longs. L'export des changements crée neuf feuilles pour la langue sélectionnée.

