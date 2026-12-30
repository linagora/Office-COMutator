# Office-COMutator

Faire tourner **sans Word** une application Windows qui pilote Word par COM : un adaptateur COM local transmet les appels à un proxy, qui produit les documents avec un moteur libre. L'application demande `Comutator.Application` au lieu de `Word.Application`, et rien d'autre n'y change. Si on ne peut pas la modifier, l'adaptateur COM peut [prendre le nom de Word](#répondre-au-nom-de-word).

**État : deux vraies applications tournent sans Word, et rien n'y change.** Avec chacun des deux moteurs, [Teamworks](docs/findings.md#un-logiciel-de-gestion-déquipes), un logiciel de gestion d'équipes, remplit et enregistre ses neuf modèles, et [Elexis](docs/findings.md#un-logiciel-de-cabinet-médical), un logiciel de cabinet médical, fait les PDF de ses documents. L'adaptateur COM sait aussi [imprimer](docs/compatibility-matrix.md#impression) un document, ou certaines de ses pages, mais cela n'a pas encore été essayé avec ces deux applications. Le proxy remplit un modèle et rend le DOCX et le PDF par son [API](docs/api.md), avec les deux moteurs. L'adaptateur COM fait de même pour l'application cliente de démonstration : dans une VM Windows, ses documents sont conformes à ceux de Word, qui ne démarre pas. C'est vrai dix fois de suite, avec cinq applications à la fois, et après une panne ([phase 4](docs/findings.md#résultat-de-la-porte-g4)). Il ne connaît encore que [peu d'appels COM](docs/compatibility-matrix.md#en-bref). Trois autres programmes écrits pour Word ont été essayés : [docx2pdf](docs/findings.md#une-application-écrite-pour-word), un [script AutoIt](docs/findings.md#un-script-autoit) et une [macro enregistrée](docs/findings.md#une-macro-enregistrée). Cette macro a été récrite en VBScript, et trois de ses instructions changent aussi. Bilan, constats et licences : [docs/findings.md](docs/findings.md). Architecture : [docs/architecture.md](docs/architecture.md).

## Principes

- Deux moteurs au choix, avec le même code : ONLYOFFICE Docs Community ou Euro-Office.
- 100 % open source, polices comprises.
- Aucune dépendance : bibliothèque standard de Python, `docbuilder`, livré avec les deux moteurs, et .NET Framework, livré avec Windows. Seule exception, pywin32, imposé par l'application cliente de test.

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

La première fois, Docker télécharge le moteur choisi et Python (`docker.io`, et `ghcr.io` pour Euro-Office), puis trois polices (`raw.githubusercontent.com`).

La commande rend la main quand le service est prêt, sur `http://127.0.0.1:9673`. Si elle échoue sans dire pourquoi, voir `docker compose logs`. Pour changer un réglage, modifier `.env` et relancer la même commande. `docker compose down --volumes` arrête tout.

| Réglage | Valeur par défaut |
|---|---|
| `COMUTATOR_ENGINE` | aucune, à choisir : `onlyoffice` ou `euro-office` |
| `COMUTATOR_TOKEN` | aucune, à créer : au moins 32 caractères, sans espace ni accent |
| `COMUTATOR_ADDRESS` | `127.0.0.1` : le service ne répond qu'à la machine elle-même |
| `COMUTATOR_PORT` | `9673` |
| `COMUTATOR_TLS` | `./tls` : le dossier où placer `cert.pem` et `key.pem` pour [chiffrer la liaison](#chiffrer-la-liaison) |
| `COMUTATOR_ALLOW_PLAINTEXT` | `no` : mettre `oui` pour ouvrir le service au réseau en clair, derrière un relais déjà chiffré |
| `COMUTATOR_FONTS` | `./fonts` : le dossier des [polices du site](#ajouter-des-polices) |
| `COMUTATOR_MAX_DOCUMENTS` | `20` documents ouverts à la fois, toutes sessions confondues |
| `COMUTATOR_MAX_SIZE_MB` | `50` Mo par modèle |
| `COMUTATOR_MAX_UNPACKED_SIZE_MB` | `500` Mo par modèle, une fois décompressé, ou converti pour un `.doc` |
| `COMUTATOR_MAX_OPERATION_SECONDS` | `60` secondes par opération, avant d'arrêter le moteur de ce document |
| `COMUTATOR_MAX_SILENCE_SECONDS` | `600` secondes sans demande avant de supprimer une session. Au moins `120` avec l'adaptateur COM, qui donne signe de vie chaque minute |
| `COMUTATOR_ENGINE_MEMORY` | `4g` pour le moteur, documents ouverts et fichiers temporaires compris ([mesures](docs/findings.md#gros-documents)) |

Les réglages `COMUTATOR_MAX_…` sont des nombres entiers, de 1 à 999999.

Opérations, erreurs et exemple complet : [docs/api.md](docs/api.md). `GET /v1/health` dit, sans jeton, si le service est prêt.

Docker relance un conteneur qui s'arrête tout seul. Un redémarrage du moteur ferme tous les documents ; un redémarrage du proxy fait aussi oublier les sessions.

Sur le poste même, le jeton et les documents circulent en clair sur `127.0.0.1`, que rien d'autre n'écoute. Pour servir d'autres postes, [chiffrer la liaison](#chiffrer-la-liaison) : sans certificat, le service refuse de s'ouvrir au réseau.

Les documents restent en mémoire vive et disparaissent à la fermeture. Si `docker info` affiche `No swap limit support`, Docker ne peut pas empêcher la machine de copier cette mémoire sur le disque : y désactiver le fichier d'échange (swap).

## Ajouter des polices

Un PDF emploie les polices du moteur, toutes libres. Celles qui manquent sont [au journal](#lire-le-journal), sauf Arial, Arial Narrow, Calibri, Cambria, Courier New et Times New Roman, remplacées par des polices de mêmes largeurs.

Les cases ☐ et ☑, le signe ✓, les flèches et les puces courantes de Symbol, Wingdings et Webdings sont dessinés dans un PDF sans rien ajouter. Leurs [autres symboles](docs/compatibility-matrix.md#symboles), comme ☒ en Wingdings, font refuser le PDF tant que la police n'est pas ajoutée.

Vérifier d'abord la licence d'une police. Microsoft [ne permet pas](https://learn.microsoft.com/en-us/typography/fonts/font-faq) de copier celles de Windows sur un serveur.

Pour ajouter des polices, déposer leurs fichiers (`.ttf`, `.otf` ou `.ttc`), lisibles par tous les comptes, dans `fonts/`, que Git ignore. Un changement dans ce dossier ne compte qu'après un redémarrage du moteur, qui ferme les documents ouverts. La seconde commande attend qu'il soit prêt :

```bash
docker compose restart engine
docker compose up --wait
```

Le DOCX garde toujours le nom des polices du modèle.

## Chiffrer la liaison

Sur le poste même, l'adaptateur COM et le service se parlent sur `127.0.0.1`, hors de portée du réseau, sans chiffrement. Pour qu'un service serve d'autres postes, chiffrer la liaison.

Placer le certificat du service et sa clé dans le dossier `tls/` (ou le dossier réglé par `COMUTATOR_TLS`) :

- `cert.pem` : la chaîne complète du certificat, au nom par lequel les postes joignent le service ;
- `key.pem` : la clé privée.

Le service sert alors en TLS. **Sans certificat, le service refuse de démarrer dès que `COMUTATOR_ADDRESS` n'est plus `127.0.0.1`.** Un site qui a déjà son propre relais chiffré devant le service peut le lever avec `COMUTATOR_ALLOW_PLAINTEXT=oui`.

Sur chaque poste, l'adaptateur COM vérifie le certificat avec les autorités que Windows connaît ; son `COMUTATOR_URL` passe alors en `https://`. Un certificat périmé, d'une autorité inconnue ou au mauvais nom fait échouer la liaison, sans qu'aucune demande ne parte. Voir [l'ADR 0010](docs/adr/0010-liaison-chiffree-entre-le-poste-et-le-service.md).

## Installer l'adaptateur COM

Il lui faut Windows 10 ou 11 à jour, dont .NET Framework 4.8 fait partie. Le compiler sur un Windows où se trouve aussi le [SDK de .NET](https://dotnet.microsoft.com/download), version 8 ou plus récente :

```powershell
powershell -ExecutionPolicy Bypass -File com-adapter\build.ps1
```

GitHub le compile aussi, pour chaque PR et à chaque changement de `main` ([où le prendre](docs/windows-setup.md#4-produire-les-documents-avec-ladaptateur-com)). Puis, sur chaque poste, sans droits d'administration :

1. Copier le dossier `artifacts\com-adapter` à un endroit où il restera.
2. Écrire l'adresse et le jeton du service dans `%LOCALAPPDATA%\Office-COMutator\adapter.env` :

   ```bash
   COMUTATOR_URL=http://127.0.0.1:9673
   COMUTATOR_TOKEN=le même que dans le .env du service
   ```

   Pour un service sur un autre poste, mettre son adresse en `https://` (voir [chiffrer la liaison](#chiffrer-la-liaison)).

3. Lancer `register.cmd`, dans le dossier copié. Il ajoute deux clés de registre et leurs sous-clés, pour ce compte seulement :

   ```text
   HKEY_CURRENT_USER\Software\Classes\Comutator.Application
   HKEY_CURRENT_USER\Software\Classes\CLSID\{1762140F-8029-4FD8-AB7F-DADEFFE8C068}
   ```

L'application cliente peut alors demander `Comutator.Application`, qu'elle soit en 32 ou en 64 bits. `unregister.cmd` retire ces clés. Aucune clé d'Office n'est lue ni changée.

Une application lancée par « Exécuter en tant qu'administrateur » pourrait ne pas trouver l'adaptateur COM : [d'après Microsoft](https://learn.microsoft.com/en-us/windows/win32/com/the-com-elevation-moniker), Windows ignore alors les clés du compte. Ce cas n'est pas essayé.

**L'adaptateur COM imprime sur l'imprimante par défaut de Windows, ou sur celle que choisit l'application cliente** : le document entier ou un choix de pages, en un ou plusieurs exemplaires ([détail](docs/compatibility-matrix.md#impression)). Comme avec Word, le nom du document se lit dans la file d'attente, même depuis d'autres postes si l'imprimante est partagée. Une imprimante qui demande un nom de fichier à l'écran, comme « Microsoft Print to PDF », est refusée.

**Un nom en `.doc` donne un DOCX**, comme avec Word quand aucun format n'est demandé. Un Word d'avant 2007, ou un logiciel qui attend l'ancien format, ne lira pas ce fichier.

**Un `.doc` ouvert n'est jamais remplacé.** Si aucun format n'est demandé, Word garde l'ancien, que le service n'écrit pas. L'application cliente doit donc donner un autre nom et demander un DOCX ou un PDF ; sinon, l'enregistrement est refusé ([détail](docs/compatibility-matrix.md#doc-ouvert)).

### Répondre au nom de Word

Une application qu'on ne peut pas modifier demande `Word.Application`. Pour qu'elle reçoive l'adaptateur COM, une fois celui-ci inscrit, lancer aussi `register-as-word.cmd`, dans le même dossier. Cette commande ajoute une clé de plus, pour ce compte seulement :

```text
HKEY_CURRENT_USER\Software\Classes\Word.Application
```

**Tous les programmes de ce compte qui demandent Word par son nom reçoivent alors l'adaptateur COM**, même ceux qui ont encore besoin du vrai Word. C'est pourquoi la commande est [à part](docs/adr/0006-nom-de-word-sur-demande.md). Elle refuse d'ajouter la clé si l'adaptateur COM n'est pas inscrit pour ce compte, ou si le compte a déjà une clé à ce nom.

Pour revenir en arrière, lancer `unregister-as-word.cmd` : le vrai Word répond de nouveau. `unregister.cmd` retire aussi ce nom. Aucune des deux commandes ne touche à cette clé si elle mène à un autre programme.

Une application lancée par « Exécuter en tant qu'administrateur » pourrait quand même recevoir le vrai Word, pour la raison dite plus haut.

### Régler Teamworks

[Teamworks](https://www.teamworks.ovh), un logiciel libre de gestion d'équipes, remplit et enregistre ses modèles avec l'adaptateur COM, sans que rien n'y change ([essai](docs/findings.md#un-logiciel-de-gestion-déquipes)). Il faut pour cela inscrire l'adaptateur COM [sous le nom de Word](#répondre-au-nom-de-word). Puis, dans l'assistant de publipostage :

- **étape 2** : choisir « Microsoft WORD » ;
- **étape 4** : **décocher « Impression »**, cochée au départ. L'adaptateur COM sait imprimer, mais cela n'a pas encore été essayé avec Teamworks ;
- **étape 4** : laisser « Aperçu avant impression sous WORD » décochée. Cochée, elle n'affiche aucun aperçu, et Teamworks attend un clic sur « Continuer » après chaque document, sauf le dernier.

Teamworks retient ces choix pour chaque catégorie de fiches : individus, contrats, candidats et candidatures. Pour imprimer un document, l'ouvrir ensuite dans un traitement de texte.

À l'étape 3, deux boutons de la liste des modèles ne marchent pas : « créer un document » et « modifier le document ». Préparer les modèles sur un poste qui a Word, puis les importer dans Teamworks.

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
| `missing_fonts` | Pour un PDF renvoyé, ou refusé faute de police, [polices](#ajouter-des-polices) du texte latin et des puces que le moteur n'a pas, ou pas en entier, vingt au plus |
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

Les [polices du site](#ajouter-des-polices) comptent. Les réglages du fichier `.env` ne comptent pas : au besoin, les écrire devant la commande, comme `COMUTATOR_MAX_SIZE_MB=100 scripts/try-templates.sh …`.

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

L'adaptateur COM se teste sous Windows avec Python 3.13, une fois [compilé](#installer-ladaptateur-com). **Ces tests ajoutent ses clés de registre pour le compte courant, puis les retirent. Par moments, ils lui donnent aussi le nom de Word** : ne lancer alors aucun autre programme qui pilote Word. Ils refusent de démarrer s'il est déjà installé, ou si le compte a déjà une clé au nom de Word. **Ils ajoutent aussi deux imprimantes qui écrivent dans un fichier et une fausse imprimante du réseau, en mettent une par défaut, empêchent Windows d'en changer lui-même et suspendent une minute son service d'impression. Ils remettent ensuite tout en place** : il leur faut un compte administrateur. Le compte Windows doit être réglé en français, comme lors du relevé des réponses de Word (`Set-Culture fr-FR`) : dates et nombres deviennent un texte selon ses réglages. Le proxy est le vrai, devant un faux moteur :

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
