# Office-COMutator

Faire tourner une application Windows qui pilote Word par COM **sans la modifier et sans Word** : un adaptateur COM local transmet les appels à un proxy, qui produit les documents avec un moteur libre.

**État : phase 2 en cours.** Le proxy remplit un modèle et rend le DOCX par son API, avec les deux moteurs. L'adaptateur COM n'existe pas encore. Constats, limites et licences : [docs/findings.md](docs/findings.md).

## Principes

- Deux moteurs au choix, avec le même code : ONLYOFFICE Docs Community ou Euro-Office.
- 100 % open source, polices comprises.
- Aucune dépendance : bibliothèque standard de Python et `docbuilder`, livré avec les deux moteurs. Seule exception, pywin32, imposé par l'application cliente de test.

## Démarrer le service

Il faut Docker Engine 25 ou plus récent, avec Compose. Choisir le moteur dans un fichier `.env`, à la racine du dépôt :

```bash
COMUTATOR_ENGINE=onlyoffice
```

Puis démarrer :

```bash
docker compose up --build --wait
```

La commande rend la main quand le service est prêt, sur `http://127.0.0.1:9673`. Pour changer de moteur, modifier `.env` et relancer la même commande. `docker compose down --volumes` arrête tout.

| Réglage | Valeur par défaut |
|---|---|
| `COMUTATOR_ENGINE` | aucune, à choisir : `onlyoffice` ou `euro-office` |
| `COMUTATOR_ADDRESS` | `127.0.0.1` : le service ne répond qu'à la machine elle-même |
| `COMUTATOR_PORT` | `9673` |

**Le service ne demande pas encore de jeton : ne pas l'ouvrir au réseau.** Pour l'instant, une demande renvoyée après une coupure est exécutée une seconde fois : dans le doute, fermer le document et recommencer. Les opérations sont décrites dans la [spec de la phase 2](https://github.com/linagora/Office-COMutator/issues/3).

## Tester

Il faut aussi Python 3.

```bash
scripts/test.sh onlyoffice
scripts/test.sh euro-office
```

Le script démarre une installation séparée, sur un port libre, la teste par l'API du proxy, puis la supprime. Les deux moteurs peuvent être testés en même temps.

GitHub lance la même suite avec chaque moteur, pour chaque PR et à chaque changement de `main`.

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
| `proxy/` | Proxy : API, sessions et règles de Word |
| `engine-adapter/` | Adaptateur moteur : pilote `docbuilder`, de la même façon pour les deux moteurs |
| `fixtures/` | Modèles et patients **fictifs**, recréés par `scripts/make_fixtures.py` |
| `tests/` | Tests du service, contrôle des documents, journal des appels COM et sondage de Word |
| `docs/` | Constats, matrice de compatibilité, préparation de Windows et décisions de conception (`docs/adr/`) |
| `artifacts/` | Documents produits, ignorés par Git |

Vocabulaire du projet : [GLOSSARY.md](GLOSSARY.md).

Ne jamais ajouter de vraies données de patients ni de secrets à ce dépôt.

## Licence

[AGPL-3.0](LICENSE). Les moteurs et les polices gardent leur propre licence.
