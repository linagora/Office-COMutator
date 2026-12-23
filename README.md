# Office-COMutator

Faire tourner une application Windows qui pilote Word par COM **sans la modifier et sans Word** : un adaptateur COM local transmet les appels à un proxy, qui produit les documents avec un moteur libre.

**État : phase 2 en cours.** Le proxy remplit un modèle et rend le DOCX et le PDF par son [API](docs/api.md), avec les deux moteurs. L'adaptateur COM n'existe pas encore. Constats, limites et licences : [docs/findings.md](docs/findings.md). Architecture : [docs/architecture.md](docs/architecture.md).

## Principes

- Deux moteurs au choix, avec le même code : ONLYOFFICE Docs Community ou Euro-Office.
- 100 % open source, polices comprises.
- Aucune dépendance : bibliothèque standard de Python et `docbuilder`, livré avec les deux moteurs. Seule exception, pywin32, imposé par l'application cliente de test.

## Démarrer le service

Il faut Docker Engine 25 ou plus récent, avec Compose. Choisir le moteur et créer un jeton dans un fichier `.env`, à la racine du dépôt et ignoré par Git :

```bash
echo "COMUTATOR_ENGINE=onlyoffice" >> .env
echo "COMUTATOR_TOKEN=$(openssl rand -hex 32)" >> .env
chmod 600 .env
```

Puis démarrer :

```bash
docker compose up --build --wait
```

La commande rend la main quand le service est prêt, sur `http://127.0.0.1:9673`. Si elle échoue sans dire pourquoi, voir `docker compose logs`. Pour changer un réglage, modifier `.env` et relancer la même commande. `docker compose down --volumes` arrête tout.

| Réglage | Valeur par défaut |
|---|---|
| `COMUTATOR_ENGINE` | aucune, à choisir : `onlyoffice` ou `euro-office` |
| `COMUTATOR_TOKEN` | aucune, à créer : au moins 32 caractères, sans espace ni accent |
| `COMUTATOR_ADDRESS` | `127.0.0.1` : le service ne répond qu'à la machine elle-même |
| `COMUTATOR_PORT` | `9673` |
| `COMUTATOR_FONTS` | `./fonts` : le dossier des [polices du site](#ajouter-des-polices) |
| `COMUTATOR_MAX_DOCUMENTS` | `20` documents ouverts à la fois, toutes sessions confondues |
| `COMUTATOR_MAX_SIZE_MB` | `50` Mo par modèle |
| `COMUTATOR_MAX_UNPACKED_SIZE_MB` | `500` Mo par modèle, une fois décompressé |
| `COMUTATOR_MAX_OPERATION_SECONDS` | `60` secondes par opération, avant d'arrêter le moteur de ce document |
| `COMUTATOR_MAX_SILENCE_SECONDS` | `600` secondes sans demande avant de supprimer une session |
| `COMUTATOR_ENGINE_MEMORY` | `4g` pour le moteur, documents ouverts et fichiers temporaires compris ([mesures](docs/findings.md#gros-documents)) |

Les réglages `COMUTATOR_MAX_…` sont des nombres entiers, de 1 à 999999.

Opérations, erreurs et exemple complet : [docs/api.md](docs/api.md). `GET /v1/health` dit, sans jeton, si le service est prêt.

Docker relance un conteneur qui s'arrête tout seul. Un redémarrage du moteur ferme tous les documents ; un redémarrage du proxy fait aussi oublier les sessions.

**Le jeton et les documents circulent en clair**, car le service n'a pas de TLS. N'ouvrir `COMUTATOR_ADDRESS` qu'à un réseau de confiance, jamais à Internet.

Les documents restent en mémoire vive et disparaissent à la fermeture. Si `docker info` affiche `No swap limit support`, Docker ne peut pas empêcher la machine de copier cette mémoire sur le disque : y désactiver le fichier d'échange (swap).

## Ajouter des polices

Un PDF s'imprime avec les polices du moteur, toutes libres. Celles qui manquent sont [au journal](#lire-le-journal), sauf Arial, Arial Narrow, Calibri, Cambria, Courier New et Times New Roman, remplacées par des polices de mêmes largeurs. Certains symboles sans police font [refuser le PDF](docs/compatibility-matrix.md#pdf).

Pour ajouter des polices, déposer leurs fichiers (`.ttf`, `.otf` ou `.ttc`), lisibles par tous les comptes, dans `fonts/`, que Git ignore. Un changement dans ce dossier ne compte qu'après un redémarrage du moteur, qui ferme les documents ouverts. La seconde commande attend qu'il soit prêt :

```bash
docker compose restart engine
docker compose up --wait
```

Le DOCX garde toujours le nom des polices du modèle.

## Lire le journal

`docker compose logs proxy` affiche une ligne JSON par opération, sans valeur, repère, identifiant ni jeton. Des documents, elle ne donne que la taille et des noms de polices :

```json
{"time": "2026-12-22T22:35:54.885+00:00", "operation": "replace", "session": 3, "document": 1, "count": 3, "result": "ok", "seconds": 0.014}
```

| Clé | Contenu |
|---|---|
| `time` | Heure de la réponse, en temps universel |
| `operation` | `create`, `open`, `replace`, `save`, `close`, `quit`, `alive`, `expire` (session supprimée après un silence) ou `health` (état du service) |
| `session`, `document` | Numéros internes, donnés dans l'ordre depuis le démarrage du proxy et dans la session |
| `bytes` | Taille du modèle reçu ou du document rendu |
| `count` | Nombre d'occurrences remplacées |
| `missing_fonts` | Pour un PDF rendu, ou refusé faute de police, [polices](#ajouter-des-polices) du texte latin et des puces qui manquent au moteur, vingt au plus |
| `repeated` | `true` quand l'appelant a renvoyé sa dernière demande : seul un enregistrement est alors refait |
| `result` | `ok`, ou l'identifiant de l'erreur rendue |
| `seconds` | Durée de l'opération |

Une clé sans objet est absente. L'état du service et `alive` reviennent sans cesse : ils ne sont notés qu'en cas d'échec. Une erreur imprévue laisse une ligne avec son type (`error`) et l'endroit du code (`at`) : dans le journal du proxy pour un résultat `internal-error`, dans celui du moteur (`docker compose logs engine`) pour `engine-failure`. Par défaut, Docker efface le journal avec le conteneur : le copier ailleurs pour le conserver.

## Tester

Il faut aussi Python 3.12 ou plus récent.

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

## Reproduire la phase 2

Sur un Mac, car le texte des PDF se lit avec un outil de macOS :

```bash
scripts/phase2.sh onlyoffice
scripts/phase2.sh euro-office
```

Le script démarre une installation séparée, produit trois DOCX et trois PDF avec l'[exemple de l'API](docs/example.py), les contrôle comme la référence, puis supprime l'installation. Les documents et le journal du proxy restent dans `artifacts/phase2/`.

## Contenu

| Dossier | Rôle |
|---|---|
| `client/` | Application cliente de démonstration, qui pilote Word par COM |
| `proxy/` | Proxy : API, sessions et règles de Word |
| `engine-adapter/` | Adaptateur moteur : pilote `docbuilder`, de la même façon pour les deux moteurs |
| `fonts/` | Polices du site, ignorées par Git |
| `fixtures/` | Modèles et patients **fictifs**, recréés par `scripts/make_fixtures.py` |
| `tests/` | Tests du service, contrôle des documents, journal des appels COM et sondage de Word |
| `docs/` | API et son exemple, architecture, constats, matrice de compatibilité, préparation de Windows et décisions de conception (`docs/adr/`) |
| `artifacts/` | Documents produits, ignorés par Git |

Vocabulaire du projet : [GLOSSARY.md](GLOSSARY.md).

Ne jamais ajouter de vraies données de patients ni de secrets à ce dépôt.

## Licence

[AGPL-3.0](LICENSE). Les moteurs et les polices gardent leur propre licence.
