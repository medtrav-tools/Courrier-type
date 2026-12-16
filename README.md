# Courrier MT

Outil Windows pour médecin du travail. Il lit le dossier salarié affiché à l'écran et prépare en quelques clics :

- **Ctrl+Alt+M** : un courrier type au confrère (motifs dans `motifs/`, par exemple HTA) ;
- **Ctrl+Alt+A** : une attestation d'aptitude (Word + PDF, exemplaire employeur et exemplaire salarié).

Tout fonctionne **en local** : capture d'écran en mémoire, reconnaissance de texte intégrée à Windows, Word. Aucune donnée n'est envoyée ni enregistrée en dehors des documents produits.

## Prérequis

- Windows 10 ou 11, avec le pack de langue français (reconnaissance de texte).
- Microsoft Word.
- Windows PowerShell 5.1, fourni avec Windows.

## Installation

1. Télécharger le dépôt (bouton **Code > Download ZIP**), faire clic droit sur le zip > Propriétés > **Débloquer**, puis décompresser.
2. Double-cliquer sur `INSTALLER.cmd`. Quatre raccourcis apparaissent sur le Bureau :
   - **Courrier MT** (Ctrl+Alt+M) ;
   - **Aptitude MT** (Ctrl+Alt+A) ;
   - **réglage des zones** ;
   - **mise à jour**.
3. Dans `local\medecins\`, renommer `exemple.json` avec le nom affiché après « User = » dans la barre de titre du logiciel métier, puis le compléter.
4. Lancer une fois le **réglage des zones**, dossier salarié ouvert. Il s'agit de tracer un rectangle autour de chaque valeur.

## Personnalisation (dossier `local/`, jamais versionné)

| Élément | Emplacement |
|---|---|
| Réglages du médecin (nom, coordonnées, lieu, dossiers d'enregistrement) | `local\medecins\<Nom>.json` |
| Signature, cachet (PNG) | `local\medecins\` |
| Modèles Word personnalisés (en-tête, logo) | `local\modeles\Courrier.dotx`, `local\modeles\Attestation_aptitude.dotx` |
| Base des métiers enrichie | `local\expositions.csv` |
| Zones de lecture | `local\zones.json` (créé par le réglage) |

Sans fichier dans `local\modeles\`, les modèles génériques de `modeles\` sont utilisés.

## Ajouter un motif de courrier

Créer `motifs\<MOTIF>.txt` : la première ligne contient `Objet : …`, une ligne vide sépare chaque paragraphe, et les champs `{…}` sont remplis automatiquement. Voir `motifs\HTA.txt`.

## Mise à jour

Double-cliquer sur le raccourci **Courrier MT - mise à jour** (ou `METTRE A JOUR.cmd`) : la dernière version est téléchargée depuis GitHub. Le dossier `local` n'est jamais modifié.

## Signature

L'image PNG d'une signature n'a pas la valeur d'une signature électronique. Pour un envoi dématérialisé, utiliser un service de signature électronique reconnu.
