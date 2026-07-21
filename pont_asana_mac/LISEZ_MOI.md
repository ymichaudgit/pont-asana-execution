# Pont Asana ↔ Excel — macOS (prototype 0.1)

Ce programme lit le classeur **Pont_Asana_Vente_Entrepot_V2.xlsx**, compare les cellules modifiées à l'onglet `00_Export_Asana`, valide les données dans Asana et produit un rapport dans `03_Rapport_Synchro`.

## Sécurité par défaut

- Le programme fonctionne en **simulation** tant que l'option `--apply` n'est pas utilisée.
- Il ne modifie jamais `Task ID` ni `Assignee Email`.
- Le responsable est identifié par le nom visible, puis validé avec le courriel protégé de `02_Listes`.
- Une ressource inconnue est rejetée; les autres modifications valides peuvent continuer.
- Les Notes sont **ajoutées à la suite**, jamais remplacées.
- Les commentaires sont ajoutés à l'activité de la tâche.
- Chaque ajout aux Notes porte un identifiant technique pour éviter un double ajout.
- Si la tâche a changé dans Asana depuis l'export, les champs structurés sont bloqués, sauf usage explicite de `--force-conflicts`.

## 1. Prérequis

- macOS avec Python 3.10 ou plus récent (`python3 --version`).
- Un jeton d'accès personnel Asana (PAT) appartenant à un utilisateur qui possède les droits requis sur le projet.
- Le fichier Excel doit être fermé pendant l'exécution.

## 2. Installation

Dans Finder, clic droit sur `installer.command`, puis **Ouvrir**. macOS peut demander une autorisation la première fois.

Ou dans Terminal:

```bash
cd /chemin/vers/pont_asana_mac
chmod +x *.command pont_asana.py
./installer.command
```

## 3. Configurer le jeton sans l'inscrire dans le programme

Pour une séance Terminal:

```bash
export ASANA_TOKEN='votre_jeton_Asana'
```

Pour le conserver dans le trousseau macOS:

```bash
security add-generic-password -a "$USER" -s "pont-asana-token" -w 'votre_jeton_Asana' -U
```

Puis, avant d'exécuter le pont:

```bash
export ASANA_TOKEN="$(security find-generic-password -a "$USER" -s "pont-asana-token" -w)"
```

Ne placez jamais le jeton dans Excel, le script ou un courriel.

## 4. Première exécution — simulation obligatoire

```bash
cd /chemin/vers/pont_asana_mac
source .venv/bin/activate
python pont_asana.py "/chemin/vers/Pont_Asana_Vente_Entrepot_V2.xlsx"
```

Résultat: un nouveau fichier `..._SIMULATION.xlsx` est créé. Ouvrez `03_Rapport_Synchro` et vérifiez chaque ligne.

## 5. Écriture réelle dans Asana

Seulement après validation du rapport:

```bash
python pont_asana.py "/chemin/vers/Pont_Asana_Vente_Entrepot_V2.xlsx" --apply
```

Ou glissez le fichier Excel sur `appliquer.command` et tapez **APPLIQUER**.

## Champs pris en charge dans ce prototype

| Champ Excel | Destination Asana | Règle |
|---|---|---|
| Responsable | Assignee | Nom sélectionné, courriel tiré de `02_Listes`, puis GID Asana |
| Début | `start_on` | Date ISO |
| Échéance | `due_on` | Date ISO |
| Progression | Champ personnalisé `Progression` | Option Asana existante seulement |
| Priorité | Champ personnalisé `Priorité` | Option Asana existante seulement |
| Ajout aux Notes | Notes/description | Ajout à la suite, avec marqueur anti-doublon |
| Commentaire Asana | Activité/commentaire | Nouveau commentaire daté par Asana |

## Limites connues du prototype

- Le marqueur anti-doublon est complet pour les Notes. Pour les commentaires, le prototype ajoute un marqueur, mais ne relit pas encore tout l'historique avant chaque envoi; ne relancez donc pas deux fois le même fichier en mode réel sans vider la colonne `Commentaire Asana`.
- Les noms exacts des champs personnalisés doivent être `Progression` et `Priorité` dans Asana.
- La désassignation est permise si le champ Responsable est volontairement vidé.
- Le script ne crée ni utilisateur, ni tâche, ni option de champ personnalisé.

## Procédure opérationnelle recommandée

1. Exporter Asana et générer le classeur Pont.
2. Distribuer le classeur à l'équipe.
3. Consolider une seule version du fichier.
4. Fermer Excel.
5. Lancer la simulation.
6. Corriger tous les `REJETÉ` et examiner les conflits.
7. Sauvegarder une copie du fichier.
8. Lancer `--apply`.
9. Archiver le fichier `_APPLIQUE.xlsx` comme preuve de synchronisation.
