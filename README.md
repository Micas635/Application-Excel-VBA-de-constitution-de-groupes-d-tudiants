# Application-Excel-VBA-de-constitution-de-groupes-d-tudiants
# Générateur de groupes aléatoires (Excel / VBA)

Application Excel/VBA qui répartit des étudiants en groupes aléatoires et équilibrés. Tout se fait par formulaires (UserForms), sans manipuler de code.

> Projet réalisé avec l'assistance de l'IA (Claude, d'Anthropic) pour l'amélioration de l'interface, l'optimisation du code et la documentation.

## Fonctionnalités

- **Importation** de listes au format CSV, TXT ou Excel, avec aperçu des données.
- **Vérification automatique** : doublons, lignes vides, noms ou prénoms manquants, puis correction guidée.
- **Deux modes de constitution** :
  - par nombre de membres par groupe ;
  - par nombre de groupes.
- **Gestion du reste** : groupe supplémentaire ou répartition équilibrée.
- **Tirage aléatoire** (mélange de Fisher-Yates) avec **historique** : consultation, renommage, suppression.
- **Sessions** : sauvegarde et reprise du travail dans un fichier `.groupe`.
- **Exportation** en Excel (.xlsx), PDF et Word (.docx), avec barre de progression.
- **Confirmations** avant les actions sensibles, y compris à la fermeture par la croix rouge.

## Prise en main

1. Téléchargez `Generateur_de_groupe.xlsm` depuis la page **Releases** du dépôt.
2. **Débloquez le fichier** : clic droit sur le fichier, **Propriétés**, cochez **Débloquer**, puis **OK**.
3. Ouvrez le classeur dans Excel et cliquez sur **Activer le contenu** (macros).
4. Cliquez sur le bouton de la feuille d'accueil pour lancer l'application.

Prérequis : Microsoft Excel pour Windows. Word est nécessaire pour l'export `.docx`.

## Utilisation

| Étape | Formulaire | Rôle |
|---|---|---|
| 1. Importation | `UF_Importation` | Choisir le fichier à importer |
| 2. Aperçu | `UF_ApercuDonnées` | Contrôler les premières lignes (nom en colonne A, prénom en colonne B) |
| 3. Vérification | `UF_Vérification` | Voir les doublons et données manquantes |
| 4. Correction | `UF_Correction` | Compléter les champs manquants |
| 5. Paramétrage | `UF_Constitution` | Choisir le mode et la valeur |
| 6. Tirage | `UF_Tirage` | Mélanger et afficher les groupes |
| 7. Gestion | `UF_GestionTirage` | Consulter, renommer, supprimer, exporter |
| 8. Sauvegarde | `UF_Enregistrer` | Enregistrer la session |

Exemple : avec 53 étudiants et des groupes de 20, l'application propose soit 20 / 20 / 13 (groupe supplémentaire), soit 18 / 18 / 17 (répartition équilibrée).

## Aspects techniques

- 12 UserForms avec un thème graphique commun.
- Traitements en temps linéaire O(n) ; dictionnaires (`Scripting.Dictionary`) pour la détection des doublons et la restauration des sessions.
- Remplissage des listes et écriture des exports en une seule opération (tableaux en mémoire).
- Gestion des erreurs et contrôles de saisie à chaque étape.

## Structure du dépôt

```
.
├── Generateur_de_groupe.xlsm      classeur (à télécharger dans Releases)
├── src/                           code VBA exporté (.bas, .frm, .frx)
├── Documentation_groupes.pdf      documentation détaillée
├── LICENSE
└── README.md
```

## Confidentialité

L'application ne contient aucune liste d'étudiants. Les fichiers importés restent sur votre ordinateur et le fichier d'origine n'est jamais modifié.

## Licence

Distribué sous licence MIT. Voir le fichier `LICENSE`.

## Auteur

A.E.Henoc
