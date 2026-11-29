# Steco Excel(ence)

Application Windows Forms (.NET Framework 4.7.2) pour préparer automatiquement des plans à partir d’une nomenclature Excel Argumat.

## Fonctionnalités

- Import d’un fichier Excel (`.xlsx`/`.xls`) de nomenclature.
- Paramétrage des colonnes à lire :
  - colonne des numéros de plans,
  - colonne de filtrage Argumat (`X`/`x` ignorés),
  - numéro de ligne de départ.
- Génération d’une liste de références à traiter (`Liste.txt`).
- Recherche dans une bibliothèque de dossiers/fichiers.
- Copie automatique des fichiers selon les cases cochées :
  - PDF (plan client + modifié STECO)
  - DXF (plan client)
  - TAG (traçage informatique)
  - XLS/JPG (traçage papier)
  - DWG (sous-traitance)
- Récapitulatif du nombre de fichiers récupérés.
- Estimation du temps de préparation/tracage.

## Prérequis

- Windows
- Visual Studio (solution WinForms)
- .NET Framework **4.7.2**
- Microsoft Excel installé (interop utilisé par l’application)

## Installation / Build

1. Cloner le dépôt.
2. Ouvrir `Steco Excel(ence).sln` dans Visual Studio.
3. Restaurer/valider les références.
4. Compiler en `Debug` ou `Release`.

> ⚠️ Le projet contient des références locales (ex. `Microsoft.Office.Interop.Excel`, `SmoothProgressBar`) pouvant pointer vers des chemins machine. Adapter les références si nécessaire.

## Utilisation

1. Lancer l’application.
2. Renseigner l’adresse de la bibliothèque (par défaut : `O:\3_Standards_Clients\Argumat\Bibliotheque`).
3. Vérifier les paramètres de colonnes/lignes.
4. Cocher les types de fichiers à récupérer.
5. Cliquer sur **Sélection nomenclature Excel Argumat** et choisir le fichier Excel.

L’application crée un dossier horodaté dans le répertoire d’exécution et y place les fichiers récupérés.

## Structure de sortie (exemple)

```text
<NomFichierExcel> du <date> à <heure>/
├─ Liste.txt
├─ Plans en PDF/
├─ Plans en DXF/
├─ TAG/
├─ XLS-JPG/
├─ DWG/
├─ ne sert à rien.txt
└─ ne sert à rien 2.txt
```

## Notes de fonctionnement

- Le splash screen rappelle de fermer Excel avant usage.
- La lecture se fait sur la première feuille Excel.
- Le traitement repose sur les 6 derniers caractères de la référence pour retrouver les dossiers de bibliothèque.

## Licence

À définir (`MIT`, `propriétaire`, etc.).
