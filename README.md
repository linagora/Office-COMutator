# Office-COMutator

Faire tourner **sans Word** une application Windows qui pilote Word par COM : un adaptateur COM local transmet les appels à un proxy, qui produit les documents avec un moteur libre. L'application demande `Comutator.Application` au lieu de `Word.Application`, et rien d'autre n'y change. Si on ne peut pas la modifier, l'adaptateur COM peut [prendre le nom de Word](docs/install-workstation.md#répondre-au-nom-de-word).

**État : deux vraies applications tournent sans Word, et rien n'y change.** Avec chacun des deux moteurs, [Teamworks](docs/findings.md#un-logiciel-de-gestion-déquipes), un logiciel de gestion d'équipes, remplit et enregistre ses neuf modèles, et [Elexis](docs/findings.md#un-logiciel-de-cabinet-médical), un logiciel de cabinet médical, fait les PDF de ses documents. L'adaptateur COM sait aussi [imprimer](docs/compatibility-matrix.md#impression) un document, ou certaines de ses pages, mais cela n'a pas encore été essayé avec ces deux applications. Le proxy remplit un modèle et rend le DOCX et le PDF par son [API](docs/api.md), avec les deux moteurs. L'adaptateur COM fait de même pour l'application cliente de démonstration : dans une VM Windows, ses documents sont conformes à ceux de Word, qui ne démarre pas. C'est vrai dix fois de suite, avec cinq applications à la fois, et après une panne ([phase 4](docs/findings.md#résultat-de-la-porte-g4)). Il ne connaît encore que [peu d'appels COM](docs/compatibility-matrix.md#en-bref). Trois autres programmes écrits pour Word ont été essayés : [docx2pdf](docs/findings.md#une-application-écrite-pour-word), un [script AutoIt](docs/findings.md#un-script-autoit) et une [macro enregistrée](docs/findings.md#une-macro-enregistrée). Cette macro a été récrite en VBScript, et trois de ses instructions changent aussi. Bilan, constats et licences : [docs/findings.md](docs/findings.md). Architecture : [docs/architecture.md](docs/architecture.md).

## Principes

- Deux moteurs au choix, avec le même code : ONLYOFFICE Docs Community ou Euro-Office.
- 100 % open source, polices comprises.
- Aucune dépendance : bibliothèque standard de Python, `docbuilder`, livré avec les deux moteurs, et .NET Framework, livré avec Windows. Seule exception, pywin32, imposé par l'application cliente de test.

## Installer

- **Serveur** — faire tourner le service qui rend les documents, dans Docker : [docs/install-server.md](docs/install-server.md).
- **Poste** — installer l'adaptateur COM sur chaque poste Windows : [docs/install-workstation.md](docs/install-workstation.md).

L'adaptateur COM parle au service, sur le poste même ou sur un serveur du réseau. Pour chiffrer la liaison entre les deux, voir la [page serveur](docs/install-server.md#chiffrer-la-liaison).

## Lire le journal

`docker compose logs proxy` affiche une ligne JSON par opération, sans valeur, repère, identifiant ni jeton. Des documents, elle ne donne que la taille et des noms de polices :

```json
{"time": "2026-12-22T22:35:54.885+00:00", "operation": "replace", "session": 3, "document": 1, "count": 3, "result": "ok", "seconds": 0.014}
```

| Clé | Contenu |
|---|---|
| `time` | Heure de la réponse, en temps universel |
| `operation` | `create`, `open`, `replace`, `home` (sélection ramenée au début), `find` (recherche sans remplacement), `type` (saisie à la place du texte trouvé), `save`, `print` (pages à imprimer), `close`, `quit`, `alive`, `expire` (session supprimée après un silence) ou `health` (état du service) |
| `session`, `document` | Numéros internes, donnés dans l'ordre depuis le démarrage du proxy et dans la session |
| `bytes` | Taille du modèle reçu ou du document renvoyé |
| `count` | Nombre d'occurrences remplacées |
| `missing_fonts` | Pour un PDF renvoyé, ou refusé faute de police, [polices](docs/install-server.md#ajouter-des-polices) du texte latin et des puces que le moteur n'a pas, ou pas en entier, vingt au plus |
| `repeated` | `true` quand l'appelant a renvoyé sa dernière demande : seuls un enregistrement et des pages à imprimer sont alors refaits |
| `result` | `ok`, ou l'identifiant de l'erreur rendue |
| `seconds` | Durée de l'opération |

Une clé sans objet est absente. L'état du service et `alive` reviennent sans cesse : ils ne sont notés qu'en cas d'échec. Une erreur imprévue laisse une ligne avec son type (`error`) et l'endroit du code (`at`) : dans le journal du proxy pour un résultat `internal-error`, dans celui du moteur (`docker compose logs engine`) pour `engine-failure`. Si le dernier endroit que cite une ligne du moteur est dans `pdf_fonts.py`, l'application cliente a bien reçu son PDF, mais le lecteur de PDF de Windows risque de le [dessiner en Arial](docs/findings.md#limites-constatées). Une impression est alors refusée. Par défaut, Docker efface le journal avec le conteneur : le copier ailleurs pour le conserver.

L'adaptateur COM a le sien sur le poste, `%LOCALAPPDATA%\Office-COMutator\adapter.log`. Il donne une ligne par appel de l'application cliente, sans valeur, texte, chemin, identifiant de session ni jeton. Ici, un membre de Word que l'adaptateur COM ne connaît pas :

```json
{"object":"Application","member":"ActiveWindow","result":"0x80020006","message":"Membre inconnu.","time":"2026-12-25T13:10:06.168+00:00","process":5192}
```

| Clé | Contenu |
|---|---|
| `object`, `member` | Objet de Word et membre appelé. `CreateInstance` est la demande de l'objet `Application`. `StayAlive`, le signe de vie de l'adaptateur COM, n'est noté qu'en cas d'échec |
| `result` | `ok`, ou le code de l'erreur rendue |
| `message` | Cause de l'erreur, ou remarque : appel sans effet, DOCX écrit sous un nom en `.doc`, `Quit` fait à la place d'une application cliente disparue |
| `pages`, `copies` | Pour `PrintOut`, nombre de pages, puis d'exemplaires. Ni le nom du document, ni celui de l'imprimante ne sont notés |
| `seconds` | Durée de l'appel |
| `time` | Heure de la réponse, en temps universel |
| `process` | Numéro du processus de l'adaptateur COM, un par objet `Application` |

Une erreur imprévue y laisse aussi son type (`error`) et l'endroit du code (`at`). Au-delà de 5 Mo, ce fichier devient `adapter.log.1` et remplace le précédent.

## Essayer ses modèles

Pour savoir quels modèles le service accepte, DOCX, DOTX ou `.doc`, donner le dossier qui les contient. Il faut aussi Python 3.9 ou plus récent.

```bash
scripts/try-templates.sh onlyoffice ~/modeles
```

Le script démarre une installation séparée, y passe chaque modèle du dossier et de ses sous-dossiers, puis la supprime. Il ne change aucun modèle, n'en garde aucune copie et n'envoie rien hors de la machine. Pour y trouver un texte à remplacer, il lit lui-même les modèles que le service accepte. Une ligne par modèle dit ce que le service en rend et, après les deux points, ce qu'il refuse :

```console
DOCX et PDF     convention.docx (textes remplacés : 12 sur 12)
DOCX seulement  lettres/rappel.docx (textes remplacés : 3 sur 3) : PDF d'un modèle qui contient un commentaire
aucun document  lettres/relance.docx : le modèle contient une ligne de tableau masquée
```

Un DOCX est essayé comme avec `Documents.Open`, un DOTX comme avec `Documents.Add`, qui [refuse plus de champs](docs/compatibility-matrix.md#modèles-refusés-à-louverture). Un `.doc` a les mêmes refus avec les deux.

Le relevé finit par le nombre de modèles pour chaque cause de refus, à chercher dans la [matrice de compatibilité](docs/compatibility-matrix.md). Le service s'arrête à la première cause : une fois celle-ci corrigée, repasser le modèle peut en montrer une autre.

Les textes remplacés sont ceux qui ressemblent à un repère, comme `{{nom}}`, `[nom]` ou `………`. S'il n'y en a pas, c'est le mot le plus long.

Les [polices du site](docs/install-server.md#ajouter-des-polices) comptent. Les réglages du fichier `.env` ne comptent pas : au besoin, les écrire devant la commande, comme `COMUTATOR_MAX_SIZE_MB=100 scripts/try-templates.sh …`.

## Vérifier ses scripts

L'adaptateur COM n'a pas tous les membres de Word. Pour trouver d'un coup ceux qui manquent à un script, sans le lancer ni ouvrir Word, avec Python 3.12 ou plus récent :

```bash
python3 scripts/find_missing_members.py lettre.vbs
```

La commande donne chaque membre manquant avec ses numéros de ligne, et échoue s'il y en a :

```console
lettre.vbs : 2 membres manquants, 5 pris en charge
  Application.ScreenUpdating : ligne 3
  Document.Bookmarks.Range.Text : lignes 5, 6
```

Chaque nom est le chemin qui mène au membre : quand `Bookmarks` manque, tout ce que le script en tire manque aussi. Elle cite de même `EnsureDispatch` de pywin32, à [remplacer par `Dispatch`](docs/compatibility-matrix.md#appels-de-lapplication-cliente).

Elle lit VBScript (`.vbs`), PowerShell (`.ps1`, `.psm1`), Python (`.py`), AutoIt (`.au3`) et les macros VBA exportées de Word (`.bas`, `.cls`, `.frm`). Lui donner ensemble tous les fichiers d'un programme, et d'un seul : deux programmes peuvent donner le même nom à des objets différents. Donner aussi les bibliothèques qu'un script AutoIt inclut, comme `Word.au3` : elle n'en lit que les fonctions appelées, et nomme les bibliothèques oubliées.

Elle ne voit pas :

- un membre appelé par un nom calculé, comme avec `CallByName` ou `getattr` ;
- les membres d'un objet de Word rangé dans un tableau ou un dictionnaire, ajouté à une liste, ou rendu par un paramètre ;
- un programme compilé : le lancer, puis chercher dans le [journal de l'adaptateur COM](#lire-le-journal) les lignes dont `result` n'est pas `ok` ;
- les évènements de Word ;
- les arguments : l'adaptateur COM [refuse](docs/compatibility-matrix.md) ceux qui n'ont jamais été comparés à Word.

Elle cite aussi les membres d'un passage que le script n'atteint jamais. Elle peut en citer un à tort, si une variable de même nom tient ailleurs autre chose qu'un objet de Word.

## Tester

Il faut aussi Python 3.12 ou plus récent.

```bash
scripts/test.sh onlyoffice
scripts/test.sh euro-office
```

Le script teste d'abord la commande qui [vérifie un script](#vérifier-ses-scripts), et les contrôles qui jugent les documents, les appels de plusieurs applications et les erreurs. Il démarre ensuite une installation séparée, sur un port libre, la teste par l'API du proxy, puis la supprime. Les deux moteurs peuvent être testés en même temps.

L'adaptateur COM se teste sous Windows avec Python 3.13, une fois [compilé](docs/install-workstation.md). **Ces tests ajoutent ses clés de registre pour le compte courant, puis les retirent. Par moments, ils lui donnent aussi le nom de Word** : ne lancer alors aucun autre programme qui pilote Word. Ils refusent de démarrer s'il est déjà installé, ou si le compte a déjà une clé au nom de Word. **Ils ajoutent aussi deux imprimantes qui écrivent dans un fichier et une fausse imprimante du réseau, en mettent une par défaut, empêchent Windows d'en changer lui-même et suspendent une minute son service d'impression. Ils remettent ensuite tout en place** : il leur faut un compte administrateur. Le compte Windows doit être réglé en français, comme lors du relevé des réponses de Word (`Set-Culture fr-FR`) : dates et nombres deviennent un texte selon ses réglages. Le proxy est le vrai, devant un faux moteur :

```powershell
python -m pip install --no-deps --require-hashes -r client/requirements.txt
python -X utf8 tests/test_com.py
```

GitHub lance le tout, avec chaque moteur et sur Windows x64 et ARM64, pour chaque PR et à chaque changement de `main`.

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

## Reproduire la phase 3

Dans la même VM que la phase 1, avec Word fermé. Ce script y touche au registre : prendre d'abord un snapshot, puis mettre l'adaptateur COM compilé dans `artifacts/com-adapter/` ([préparation](docs/windows-setup.md#4-produire-les-documents-avec-ladaptateur-com)).

```bash
scripts/phase3.sh onlyoffice
scripts/phase3.sh euro-office
```

Il démarre une installation séparée, qui n'écoute que dans le réseau de Parallels. Dans la VM, il ajoute les clés de registre de l'adaptateur COM, lance l'application cliente de la phase 1, changée d'une ligne, puis retire tout. Il contrôle enfin les documents comme la référence. Les documents et les journaux restent dans `artifacts/phase3/`.

## Reproduire la phase 4

Dans la même VM et avec le même programme compilé que la phase 3, Word fermé :

```bash
scripts/phase4.sh onlyoffice
scripts/phase4.sh euro-office
scripts/phase4.sh word
```

Avec un moteur, le script prépare et retire tout comme à la phase 3. Avec le même service, il lance l'application cliente dix fois de suite, puis cinq à la fois, chacune avec ses patients, puis de nouveau cinq, à côté d'une sixième qu'il tue. Il essaie ensuite des pannes et des erreurs : application tuée puis relancée, modèle absent, texte introuvable, fichier verrouillé, service arrêté. Avec `word`, il pilote Word, pour comparer les durées.

Il compare les documents des dix séries à la référence, texte et place de chaque mot, et les fait ouvrir par Word. Il vérifie que les autres ne contiennent que les valeurs de leur application, et compare les erreurs à celles de Word. Le relevé est dans `artifacts/phase4/` ([détail](docs/windows-setup.md#5-qualifier-les-deux-moteurs)).

## Rejouer les appels de Teamworks

Dans la même VM et avec le même programme compilé que la phase 3, Word fermé. Mettre d'abord les modèles et leurs valeurs, fictives, dans `artifacts/replay/modeles/` ([préparation](docs/windows-setup.md#6-rejouer-les-appels-de-teamworks)).

```bash
scripts/replay-teamworks.sh word
scripts/replay-teamworks.sh onlyoffice
scripts/replay-teamworks.sh euro-office
```

Un petit programme remplit chaque modèle avec les mêmes appels que [Teamworks](https://github.com/Noethys/Teamworks), un logiciel libre de gestion d'équipes, mais sans imprimer. La première commande le lance avec Word. Les deux autres le lancent avec l'adaptateur COM, puis comparent ses documents à ceux de Word. Le relevé est dans `artifacts/replay/`.

## Contenu

| Dossier | Rôle |
|---|---|
| `client/` | Applications clientes d'essai, qui pilotent Word par COM : celle de démonstration, et celle qui fait les appels de Teamworks |
| `com-adapter/` | Adaptateur COM : le programme Windows qui répond à la place de Word, et ses commandes d'installation |
| `proxy/` | Proxy : API, sessions et règles de Word |
| `engine-adapter/` | Adaptateur moteur : pilote `docbuilder`, de la même façon pour les deux moteurs |
| `fonts/` | Polices du site, ignorées par Git |
| `fixtures/` | Modèles, recréés par `scripts/make_fixtures.py`, et patients **fictifs**, dont ceux de chaque application quand plusieurs travaillent à la fois. Dans `pdf/`, un PDF de chaque moteur pour les tests sous Windows |
| `tests/` | Tests du service et de l'adaptateur COM, contrôle des documents, journal des appels COM et sondage de Word |
| `docs/` | API et son exemple, architecture, constats, matrice de compatibilité, préparation de Windows et décisions de conception (`docs/adr/`) |
| `artifacts/` | Documents produits, ignorés par Git |

Vocabulaire du projet : [GLOSSARY.md](GLOSSARY.md).

Ne jamais ajouter de vraies données de patients ni de secrets à ce dépôt.

## Licence

[AGPL-3.0](LICENSE). Les moteurs et les polices gardent leur propre licence.
