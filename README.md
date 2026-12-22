# Office-COMutator

Faire tourner une application Windows qui pilote Word par COM **sans la modifier et sans Word** : un adaptateur COM local transmet les appels à un proxy, qui produit les documents avec un moteur libre.

**État : phase 0 terminée** (génération de DOCX dans un conteneur, sans COM). Le proxy et l'adaptateur COM n'existent pas encore. Constats, limites et licences : [docs/findings.md](docs/findings.md).

## Principes

- Deux moteurs au choix, avec le même code : ONLYOFFICE Docs Community ou Euro-Office.
- 100 % open source, polices comprises.
- Aucune dépendance : bibliothèque standard de Python et `docbuilder`, livré avec les deux moteurs.

## Reproduire la phase 0

Il faut Docker et Python 3. Aucune variable d'environnement.

```bash
scripts/phase0.sh onlyoffice
scripts/phase0.sh euro-office
```

Le script construit l'image, lance les tests du moteur, produit un DOCX par ligne de `fixtures/patients.csv` dans `artifacts/phase0/<moteur>/`, puis compare chaque document au modèle rempli. Les conteneurs tournent sans réseau, sans privilège et en lecture seule.

## Contenu

| Dossier | Rôle |
|---|---|
| `engine-adapter/` | Pilote `docbuilder` ; un seul adaptateur pour les deux moteurs |
| `fixtures/` | Modèles et patients **fictifs**, recréés par `scripts/make_fixtures.py` |
| `tests/` | Tests du moteur (dans le conteneur) et contrôle des documents (sur l'hôte) |
| `artifacts/` | Documents produits, ignorés par Git |

Ne jamais ajouter de vraies données de patients ni de secrets à ce dépôt.

## Licence

[AGPL-3.0](LICENSE). Les moteurs et les polices gardent leur propre licence.
