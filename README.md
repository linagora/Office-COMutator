# Office-COMutator

Faire tourner une application Windows qui pilote Word par COM **sans la modifier et sans Word** : un adaptateur COM local transmet les appels à un proxy, qui produit les documents avec un moteur libre.

**État : phases 0 et 1 terminées.** Un conteneur génère les DOCX sans COM, et Word fournit la référence à atteindre. Le proxy et l'adaptateur COM n'existent pas encore. Constats, limites et licences : [docs/findings.md](docs/findings.md).

## Principes

- Deux moteurs au choix, avec le même code : ONLYOFFICE Docs Community ou Euro-Office.
- 100 % open source, polices comprises.
- Aucune dépendance : bibliothèque standard de Python et `docbuilder`, livré avec les deux moteurs. Seule exception, pywin32, imposé par l'application cliente de test.

## Reproduire la phase 0

Il faut Docker et Python 3. Aucune variable d'environnement.

```bash
scripts/phase0.sh onlyoffice
scripts/phase0.sh euro-office
```

Le script construit l'image, lance les tests du moteur, produit un DOCX par ligne de `fixtures/patients.csv` dans `artifacts/phase0/<moteur>/`, puis compare chaque document au modèle rempli. Les conteneurs tournent sans réseau, sans privilège et en lecture seule.

## Reproduire la phase 1

Il faut une VM Windows avec Word, préparée selon [docs/windows-setup.md](docs/windows-setup.md).

```bash
scripts/phase1.sh
```

Le script lance l'application cliente avec Word, produit les documents de référence dans `artifacts/reference/`, puis vérifie leur contenu et leur reproductibilité. Appels COM et erreurs relevés : [docs/compatibility-matrix.md](docs/compatibility-matrix.md).

## Contenu

| Dossier | Rôle |
|---|---|
| `client/` | Application cliente de démonstration, qui pilote Word par COM |
| `engine-adapter/` | Pilote `docbuilder` ; un seul adaptateur pour les deux moteurs |
| `fixtures/` | Modèles et patients **fictifs**, recréés par `scripts/make_fixtures.py` |
| `tests/` | Tests du moteur, contrôle des documents, journal des appels COM et sondage de Word |
| `docs/` | Constats, matrice de compatibilité, préparation de Windows et décisions de conception (`docs/adr/`) |
| `artifacts/` | Documents produits, ignorés par Git |

Vocabulaire du projet : [GLOSSARY.md](GLOSSARY.md).

Ne jamais ajouter de vraies données de patients ni de secrets à ce dépôt.

## Licence

[AGPL-3.0](LICENSE). Les moteurs et les polices gardent leur propre licence.
