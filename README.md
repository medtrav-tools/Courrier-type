# Courrier MT

Outil Windows pour médecin du travail. Il lit le dossier salarié affiché à l'écran et prépare en quelques clics :

- **Ctrl+Alt+M** : un courrier type au confrère (motifs dans `motifs/`, par exemple HTA) ;
- **Ctrl+Alt+A** : une attestation d'aptitude (Word + PDF, exemplaire employeur et exemplaire salarié) ;
- **Ctrl+Alt+O** : un bon « Examens complémentaires prescrits » (Word + PDF) : on coche les examens, on écrit les autres.

Tout fonctionne **en local** : capture d'écran en mémoire, reconnaissance de texte intégrée à Windows, Word. Aucune donnée n'est envoyée ni enregistrée en dehors des documents produits.

## Prérequis

- Windows 10 ou 11, avec le pack de langue français (reconnaissance de texte).
- Microsoft Word.
- Windows PowerShell 5.1, fourni avec Windows.

## Installation

1. Télécharger le dépôt (bouton **Code > Download ZIP**), faire clic droit sur le zip > Propriétés > **Débloquer**, puis décompresser.
2. Ouvrir le logiciel métier sur un dossier salarié, puis double-cliquer sur `INSTALLER.cmd`. Une seule icône apparaît sur le Bureau, **Courrier MT** (l'app de réglage). Les autres raccourcis sont dans le menu **Démarrer > Courrier MT** :
   - **Ctrl+Alt+M** : courrier au confrère ;
   - **Ctrl+Alt+A** : attestation d'aptitude ;
   - **Ctrl+Alt+O** : bon d'examens complémentaires ;
   - réglage des zones, mise à jour.
3. L'**app Courrier MT** s'ouvre dans sa propre fenêtre. La première fois, elle déroule un assistant en trois écrans (deux minutes) :
   - **Moi** : coordonnées et signature. Le nom est lu dans la barre de titre du logiciel ;
   - **Mon style** : un courrier d'exemple ; on clique sur une phrase pour choisir sa formulation (tutoiement ou vouvoiement, formule d'appel, ouverture, demande, suivi, remerciement, formule finale). Le choix s'applique à tous les courriers ;
   - **C'est prêt** : choix des motifs et réglage des zones de lecture.

Ensuite, l'icône **Courrier MT** ouvre l'écran d'accueil : profil, style, motifs et zones, mise à jour. L'app est servie par le poste lui-même (adresse `localhost`, fenêtre Edge sans barre d'adresse) : rien ne part sur internet.

## Personnalisation (dossier `local/`, jamais versionné)

| Élément | Emplacement |
|---|---|
| Réglages du médecin (coordonnées, style d'écriture, motifs affichés) : à modifier avec l'assistant | `local\medecins\<Nom>.json` |
| Signature, cachet (PNG) | `local\medecins\` |
| Modèles Word personnalisés (en-tête, logo) | `local\modeles\Courrier.dotx`, `local\modeles\Attestation_aptitude.dotx` |
| Base des métiers (type de poste de sécurité proposé) | `local\expositions.csv` |
| Zones de lecture | `local\zones.json` (créé par le réglage) |

Sans fichier dans `local\modeles\`, les modèles de `modeles\` sont utilisés.

**Papier à en-tête des courriers** : `modeles\Courrier.dotx`, commun à tout le service et distribué par la mise à jour. Courrier MT en reprend l'en-tête, le pied de page et la police, et écrit lui-même le corps du courrier (coordonnées du médecin, date du jour, objet, texte, signature). Un médecin peut déposer un papier personnel dans l'app (Mon profil > Plus d'options).

## Gérer les courriers types

Dans l'app **Courrier MT**, bouton **Mes courriers** : on écrit directement dans le courrier d'exemple, comme dans Word. Les étiquettes bleues (nom du salarié, âge, TA…) se remplissent toutes seules et s'ajoutent avec le menu **Insérer** ; les phrases orange suivent le style du médecin et se changent d'un clic (pour tous ses courriers). On peut créer, dupliquer, exporter ou importer un courrier (.txt), et choisir s'il est proposé dans Ctrl+Alt+M.

Les courriers communs (`motifs\`) ne sont jamais modifiés : un changement crée une version personnelle dans `local\motifs\`, qui les remplace sur ce poste (bouton « Revenir à la version commune »). Pour qu'un courrier devienne commun à tous, il faut l'ajouter à `motifs\` dans le dépôt.

## Ce que je cherche (recueil par motif)

Chaque courrier type peut proposer, dans Ctrl+Alt+M, une liste de ce qu'il faut rechercher pour ce motif (exemples fournis : SAOS, Goitre, Hypoacousie, Paresthésies).

Pour ajouter, modifier ou supprimer des cases : dans Ctrl+Alt+M, lien **Ajouter, modifier ou supprimer ces cases…** sous les cases (l'app s'ouvre sur ce courrier, et la fenêtre se met à jour quand on y revient) ; ou dans l'app, **Mes courriers >** le courrier **> onglet « Ce que je cherche »** : boutons + Case, + Champ, + Liste et ✕. Le lien **Options avancées** donne le reste (déplacer, changer le type, choisir les phrases, mode texte).

Le bouton « Écrire en mode texte » donne la même liste en texte, une ligne par élément :

| Ligne | Dans Ctrl+Alt+M | Dans le courrier |
|---|---|---|
| `# Signes diurnes` | un titre de groupe | « Signes diurnes : … » |
| `[ ] Asthénie` | une case : cochée = présent ; non cochée = rien, ou « pas de … » si « Écrire aussi ce qui n'est pas coché » est coché | « asthénie » ou « pas d'asthénie » |
| `[ ] Signe de Tinel = Tinel positif \| Tinel négatif` | une case avec ses phrases | « Tinel positif » ou « Tinel négatif » |
| `Score d'Epworth : ___ /24` | un champ | « score d'Epworth à 14/24 » |
| `Côté : ( ) droit \| gauche \| bilatéral` | une liste de choix | « côté droit » |
| `Depuis : ___ = évoluant depuis {}` | un champ avec sa phrase | « évoluant depuis 6 mois » |

Les phrases s'écrivent à la place de l'étiquette **Ce que je cherche** (`{RECUEIL}`), ou à la fin du premier paragraphe s'il n'y en a pas. Exemple : « Signes diurnes : asthénie, céphalées matinales et score d'Epworth à 14/24, sans somnolence diurne. » La TA et les facteurs de risque cardiovasculaire ne s'affichent que pour les courriers qui les utilisent (HTA).

Dans le fichier `.txt`, la liste suit la ligne `--- Recueil ---`, après le texte du courrier.

## Bon d'examens complémentaires (Ctrl+Alt+O)

Remplace le bon papier « Examens complémentaires prescrits » : la fenêtre reprend l'identité lue à l'écran, toutes les cases du bon (explorations fonctionnelles, imagerie, biologie) et un champ **Autres** où l'on écrit ce qu'on veut, un examen par ligne. Le bon reproduit le bon papier (A5 paysage : logo, « BON N° », lignes pointillées, cadre cachet et signature, tableau des actes, mentions de bas de page ; logo dans `modeles\logo_bon.jpg`), puis s'ouvre dans Word ; une copie PDF est enregistrée à côté (dossier `Documents\Bons d'examens`).

Le bon se fait aussi **depuis Ctrl+Alt+M** : rubrique **Bon d'examens complémentaires**, en bas de la fenêtre. Fermée par défaut, elle s'ouvre quand on coche **Oui** (mêmes cases, même champ Autres). En validant, deux documents s'ouvrent dans Word : le courrier et le bon.

- **Bon n°** : facultatif ; le dernier numéro saisi + 1 est proposé (mémorisé dans `local\bon_examens.json`).
- **Né(e) le** : lu à l'écran si la zone « Date de naissance » est réglée (Réglage des zones), sinon à taper.
- **Liste des examens** : `donnees\examens.txt` (un examen par ligne, `# Titre` pour un groupe). Une version personnelle dans `local\examens.txt` la remplace sur le poste.

## Format d'un courrier type

Créer `motifs\<MOTIF>.txt` : la première ligne contient `Objet : …`, une ligne vide sépare chaque paragraphe, et les champs `{…}` sont remplis automatiquement. Voir `motifs\HTA.txt`.

Le motif ne contient que la partie médicale. Les phrases propres à chaque médecin s'insèrent avec `{OUVERTURE}`, `{DEMANDE}`, `{SUIVI}` et `{REMERCIEMENT}` ; la formule d'appel et la formule finale sont ajoutées par le modèle Word. Les propositions de l'assistant sont dans `donnees\style.json`.

## Mise à jour

Double-cliquer sur le raccourci **Courrier MT - mise à jour** (ou `METTRE A JOUR.cmd`) : la dernière version est téléchargée depuis GitHub. Le dossier `local` n'est jamais modifié.

La mise à jour range aussi les raccourcis : une icône sur le Bureau, le reste dans le menu Démarrer.

Un modèle Word personnel (`local\modeles\Courrier.dotx`) garde sa mise en page : les lignes « Cher(e) confrère, » et « Confraternellement, » y sont remplacées par les formules choisies.

## Signature

L'image PNG d'une signature n'a pas la valeur d'une signature électronique. Pour un envoi dématérialisé, utiliser un service de signature électronique reconnu.
