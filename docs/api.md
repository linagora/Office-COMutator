# API du proxy

Tout ce qu'il faut pour écrire l'adaptateur COM, ou tout autre appelant, sans lire le code du proxy. Installation et réglages : [README](../README.md). Valeurs acceptées et réponses de Word : [matrice de compatibilité](compatibility-matrix.md).

## Exemple complet

[example.py](example.py) fait par l'API ce que l'application cliente fait par COM : un DOCX et un PDF pour chaque patient fictif. Service démarré, depuis la racine du dépôt :

```bash
(set -a; . ./.env; python3 docs/example.py fixtures/template.docx fixtures/patients.csv artifacts/exemple)
```

Les tests lancent cette commande avec chaque moteur.

## Règles communes

- **Adresse** : `http://127.0.0.1:9673` par défaut, en HTTP/1.1. Une connexion peut servir à plusieurs demandes. Le proxy la ferme après dix minutes de silence, après l'état du service et après certaines erreurs ; la réponse porte alors l'en-tête `Connection: close`.
- **Jeton** : en-tête `Authorization: Bearer` suivi du jeton, partout sauf pour l'état du service.
- **Contenu** : un document part et revient tel quel, tout le reste est un objet JSON, en UTF-8. L'en-tête `Content-Length` est obligatoire avec `POST` et `PUT`, même à zéro ; l'envoi par morceaux (`Transfer-Encoding`) est refusé.
- **Arguments** : ils portent les noms et les numéros de Word. Un argument omis, ou `null`, n'est accepté que si son effet a été relevé dans Word.
- **Identifiant de session** : au moins 32 chiffres hexadécimaux, tirés au hasard par l'appelant pour chaque session. Il donne accès aux documents : ne pas l'écrire dans un journal.
- **Numéro d'opération** : une fois la session créée, chacune de ses opérations porte l'en-tête `Operation-Number` : 1, puis 2, et ainsi de suite. Toute réponse fait passer au numéro suivant, même une erreur, sauf [quatre](#erreurs).
- **Une demande à la fois par session** : la suivante attend. Les sessions ne s'attendent pas entre elles.
- **Délai d'attente** : le proxy arrête une opération après `COMUTATOR_MAX_OPERATION_SECONDS`, 60 secondes par défaut. L'appelant doit attendre plus longtemps, par exemple 70 secondes.

## Opérations

| Opération | Demande | Numéro |
|---|---|---|
| [Créer une session](#créer-une-session) | `PUT /v1/sessions/{session}` | non |
| [Ouvrir un document](#ouvrir-un-document) | `POST /v1/sessions/{session}/documents` | oui |
| [Remplacer](#remplacer) | `POST /v1/sessions/{session}/documents/{document}/replace` | oui |
| [Revenir au début](#revenir-au-début) | `POST /v1/sessions/{session}/documents/{document}/home` | oui |
| [Chercher](#chercher) | `POST /v1/sessions/{session}/documents/{document}/find` | oui |
| [Taper](#taper) | `POST /v1/sessions/{session}/documents/{document}/type` | oui |
| [Enregistrer](#enregistrer) | `POST /v1/sessions/{session}/documents/{document}/save` | oui |
| [Donner les pages à imprimer](#donner-les-pages-à-imprimer) | `POST /v1/sessions/{session}/documents/{document}/print` | oui |
| [Fermer un document](#fermer-un-document) | `POST /v1/sessions/{session}/documents/{document}/close` | oui |
| [Quitter](#quitter) | `POST /v1/sessions/{session}/quit` | oui |
| [Donner signe de vie](#donner-signe-de-vie) | `POST /v1/sessions/{session}/alive` | non |
| [État du service](#état-du-service) | `GET /v1/health` | non |

Une opération réussie répond 200.

### Créer une session

```json
{"application": "word", "version": "0.1.0"}
```

Réponse : `{"version": "0.1.0"}`, le numéro du service. `word` est la seule application imitée. Créer de nouveau une session en cours est sans effet : ses documents restent ouverts.

`version` est le numéro de l'adaptateur COM. Le service accepte le sien et le mineur précédent (le correctif ne compte pas), et refuse les autres par `incompatible-version`, qui donne les deux numéros. L'argument est facultatif : un programme qui appelle l'API sans passer par l'adaptateur COM l'omet, et le service ne lui applique alors aucun contrôle de version. L'adaptateur COM, lui, refuse un service plus ancien que lui : une mise à jour d'un poste commence toujours par le service.

### Ouvrir un document

Le contenu de la demande est celui du modèle : un DOCX, un DOTX ou un `.doc` (Word 97 à 2003). Ni son chemin ni son nom ne sont envoyés, sauf l'extension.

```json
{"document": "9f2c41d07b6e4a5f8c3d1e0a72b59c64", "old_format": false}
```

Cet identifiant ne vaut que dans la session. `old_format` vaut `true` pour un `.doc` dans l'ancien format de Word, que le service lit mais n'écrit pas : ne jamais [remplacer ce fichier](compatibility-matrix.md#doc-ouvert). Un modèle abîmé, ou que le moteur ne rendrait pas comme Word, est refusé ([liste](compatibility-matrix.md#modèles-refusés-à-louverture)).

Deux arguments peuvent suivre l'adresse, comme `/v1/sessions/{session}/documents?method=Add&extension=dotx` :

- `method` : `Open`, comme `Documents.Open`, ou `Add`, comme `Documents.Add`. Omis, il vaut `Open`. Avec `Add`, le document est nouveau : sans auteur, créé à l'instant, et à sa première révision.
- `extension` : celle du nom du modèle, sans point ni majuscules, si c'est `docx`, `dotx`, `docm` ou `dotm`. Sinon, l'omettre, même pour un `.doc` : le service le reconnaît à son contenu. Word refuse un modèle dont l'extension annonce un autre contenu que le sien, et le proxy aussi. Un DOTX sans son extension n'est accepté qu'avec `Add`.

### Remplacer

Remplace un texte dans tout le corps du document. Les arguments sont ceux de `Find.Execute` :

```json
{"FindText": "{{nom}}", "MatchCase": true, "ReplaceWith": "Dupont", "Replace": 2}
```

```json
{"found": true, "count": 3}
```

`found` est la réponse de `Find.Execute` dans Word, et `count` le nombre d'occurrences remplacées. Un repère absent n'est pas une erreur : `found` vaut `false`.

| Argument | Valeurs acceptées | Peut être omis |
|---|---|---|
| `FindText` | 255 caractères au plus, [lettres latines et ponctuation](compatibility-matrix.md#selon-le-texte-cherché) ; refusé s'il peut se trouver dans [une date](compatibility-matrix.md#selon-le-texte-cherché) que Word met à jour | non |
| `MatchCase` | `true`, ou `false` si le texte cherché commence par [un symbole](compatibility-matrix.md#selon-le-texte-cherché) | oui, vaut `false` |
| `MatchWholeWord`, `MatchWildcards`, `MatchSoundsLike`, `MatchAllWordForms`, `Format` | `false` | oui |
| `Forward` | `true` | oui |
| `Wrap` | `0`, ou `1`, qui donne [le même résultat](compatibility-matrix.md#selon-wrap) | oui, vaut `0` |
| `ReplaceWith` | 255 caractères au plus, [codes `^p`, `^^` et `^&`](compatibility-matrix.md#selon-la-valeur) compris | oui, supprime le texte trouvé |
| `Replace` | `2` | non |
| `object` : l'objet de Word dont vient `Find` | `"Content"`, ou `"Selection"` si la [sélection](#chercher) est au début du document | oui, vaut `"Content"` |

### Revenir au début

Ramène la sélection au début du document, comme `Selection.HomeKey`. Elle y est déjà à l'ouverture.

```json
{"Unit": 6}
```

Réponse : `{}`. `6`, le document entier, est la seule valeur acceptée. `Extend` peut s'y ajouter, s'il vaut `0`.

### Chercher

Cherche un texte vers l'avant, à partir de la sélection, sans rien changer au document. Les arguments sont ceux de `Selection.Find.Execute` :

```json
{"FindText": "{{nom}}", "MatchCase": true}
```

```json
{"found": true}
```

Un texte trouvé devient la sélection. Sinon, elle ne bouge pas. Ensuite, comme dans Word :

- la recherche du texte sélectionné part de sa fin : la répéter donne l'occurrence suivante, puis `false` après la dernière ;
- celle d'un autre texte se limite au texte sélectionné. Pour chercher dans tout le document, revenir d'abord au début.

Arguments et valeurs acceptées sont ceux d'un [remplacement](#remplacer), sans `ReplaceWith`, `Replace` ni `object`. `Wrap` ne peut valoir `1` que si la sélection est au début du document. Un repère qu'aucune valeur simple ne pourrait [remplacer](compatibility-matrix.md#selon-lemplacement-du-repère) est refusé aussi.

Si la sélection n'est plus au début, un remplacement qui change le document la fait oublier. Toute recherche et toute saisie sont alors refusées jusqu'au prochain retour au début.

### Taper

Écrit un texte à la place de celui qu'une [recherche](#chercher) vient de trouver, comme `Selection.TypeText` :

```json
{"Text": "1, rue du Lac\n69000 Lyon"}
```

Réponse : `{}`. La sélection passe juste après le texte écrit, et la recherche suivante part de là : même si ce texte contient le repère, elle va au suivant.

`Text` compte 32 767 caractères au plus, mesurés en UTF-16 : un emoji compte pour deux. Il est écrit tel quel, sans code `^`, avec la mise en forme du premier caractère du repère. `\r`, `\n` et `\r\n` commencent un nouveau paragraphe. Un texte vide ne change rien : le repère reste, et reste sélectionné.

Taper au début du document, ou deux fois de suite, est refusé. Taper à la place d'un repère l'est comme le [remplacer](compatibility-matrix.md#selon-lemplacement-du-repère), et aussi quand il est écrit de droite à gauche ou porte un [réglage de police](compatibility-matrix.md#plage-et-sélection) que Word retirerait du texte tapé.

### Enregistrer

Avec `SaveAs2`, en DOCX (`12`, ou `16`, le format par défaut de Word, qui est le même) ou en PDF (`17`) :

```json
{"method": "SaveAs2", "FileFormat": 12}
```

Avec `ExportAsFixedFormat`, en PDF :

```json
{"method": "ExportAsFixedFormat", "ExportFormat": 17}
```

La réponse est le contenu du fichier. Le document reste ouvert, et modifiable. `FileName` et `OutputFileName` sont refusés : l'appelant écrit lui-même le fichier. Certains documents ne s'enregistrent qu'en DOCX, comme ceux qui affichent la date du jour ([liste](compatibility-matrix.md#pdf)).

Tous les autres arguments peuvent être omis, ou donnés à la valeur par défaut de Word :

| Autres arguments de `SaveAs2` | Valeur |
|---|---|
| `LockComments`, `ReadOnlyRecommended`, `EmbedTrueTypeFonts`, `SaveNativePictureFormat`, `SaveFormsData`, `SaveAsAOCELetter`, `InsertLineBreaks`, `AllowSubstitutions`, `AddBiDiMarks` | `false` |
| `AddToRecentFiles` | `true` |
| `Password`, `WritePassword` | `""` |
| `Encoding`, `LineEnding`, `CompatibilityMode` | `0` |

| Autres arguments d'`ExportAsFixedFormat` | Valeur |
|---|---|
| `OpenAfterExport`, `IncludeDocProps`, `UseISO19005_1` | `false` |
| `KeepIRM`, `DocStructureTags`, `BitmapMissingFonts` | `true` |
| `OptimizeFor`, `Range`, `Item`, `CreateBookmarks` | `0` |
| `From`, `To` | `1` |

Trois d'entre eux acceptent d'autres valeurs, et toute autre est refusée :

- `AddToRecentFiles` : `false` et `-1`, qui ne changent rien.
- `IncludeDocProps` : `true`. Le PDF reçoit alors les propriétés du document (titre, sujet, auteur, mots-clés), comme avec `SaveAs2`.
- `CompatibilityMode`, pour un DOCX : le [mode que le modèle a déjà](compatibility-matrix.md#save-et-arguments-courants).

### Donner les pages à imprimer

Donne les pages qu'imprimerait `Document.PrintOut`, sans rien changer au document :

```json
{"Range": 4, "Pages": "2-4,1", "Copies": 2}
```

La réponse est le contenu d'un PDF, avec toutes les pages du document. Son en-tête `Print-Settings` dit lesquelles imprimer, et comment :

```json
{"copies": 2, "collate": true, "pages": [[2, 4, 1], [1, 1, 1]]}
```

`pages` donne ces pages dans l'ordre, par suites : la première, la dernière et le pas. `[2, 4, 1]` veut dire 2 3 4, `[5, 4, -1]` veut dire 5 4, et `[1, 5, 2]` veut dire 1 3 5. `copies` est le nombre d'exemplaires. Si `collate` vaut `true`, ils sortent l'un après l'autre (1 2 3, 1 2 3) ; sinon, chaque page sort autant de fois (1 1, 2 2, 3 3).

L'appelant envoie lui-même les pages à l'imprimante, dont le proxy ne sait rien. Un document qui ne s'enregistre pas [en PDF](compatibility-matrix.md#pdf) ne s'imprime pas non plus. Est refusé aussi celui dont une police n'a pas pu être [corrigée pour Windows](findings.md#limites-constatées).

Tous les arguments peuvent être omis, ou donnés à leur valeur par défaut. Le document s'imprime alors en entier :

| Arguments de `PrintOut` | Valeur |
|---|---|
| `Append`, `PrintToFile`, `ManualDuplexPrint` | `false` |
| `Background`, `Collate` | `true` |
| `Range`, `PageType`, `PrintZoomColumn`, `PrintZoomRow`, `PrintZoomPaperWidth`, `PrintZoomPaperHeight` | `0` |
| `Item` | `7` |
| `Copies` | `1` |
| `OutputFileName`, `From`, `To`, `Pages`, `ActivePrinterMacGX` | `""` |

Neuf d'entre eux acceptent d'autres valeurs, et toute autre est refusée :

- `Range` : `3`, les pages de `From` à `To`, ou `4`, celles de `Pages`. Ces trois arguments sont sans effet avec un autre `Range`.
- `From`, `To` : un numéro de page, en texte. Il en suffit d'un. `From` peut aussi valoir `"0"`, qui part du début.
- `Pages` : des numéros et des suites, séparés par une virgule ou un point-virgule, en 255 caractères au plus. `5-4` va à l'envers, `4-` va jusqu'à la fin, et `-2` part du début.
- `PageType` : `1` ne garde que les pages impaires, et `2` les paires.
- `Copies` : de `1` à `32767`, en nombre entier ou en chiffres dans un texte.
- `Collate` : `false`. Omis, il garde la dernière valeur donnée dans la session.
- `Background` : `false`, qui ne change rien.
- `Item` : `0`, le document sans ses marques. Celui qui en a n'a pas de PDF.

Les pages que le document n'a pas sont ignorées. S'il n'en reste aucune, la réponse est l'erreur `no-page`. Un document qui ne [numérote pas ses pages de 1 à n](compatibility-matrix.md#impression) ne s'imprime qu'en entier.

### Fermer un document

```json
{"SaveChanges": 0}
```

Réponse : `{}`. Le document est effacé. `0` est la seule valeur acceptée. `OriginalFormat` (`0`, `1` ou `2`) et `RouteDocument` (`true` ou `false`) peuvent s'y ajouter, sans effet.

### Quitter

Même contenu et même réponse que pour fermer un document. Tous les documents de la session sont fermés.

### Donner signe de vie

Sans contenu, avec `Content-Length: 0`. Réponse : `{}`.

Une session sans demande est supprimée après dix minutes (`COMUTATOR_MAX_SILENCE_SECONDS`), avec ses documents, comme si Word avait été quitté. Toute demande repousse ce délai, qui ne court pas pendant une opération. Pour garder une session au repos, donner signe de vie chaque minute, par exemple.

### État du service

Seule opération sans jeton. Réponse en cinq secondes au plus : `{"ready": true, "version": "0.1.0"}`, ou l'erreur `engine-failure`. Le champ `version` est le numéro du service, le même que celui de l'adaptateur COM compatible.

## Erreurs

```json
{"error": {"id": "unknown-document", "code": "0x80010108", "message": "Le document n'existe pas dans cette session, ou il a été fermé."}}
```

`id` ne change jamais. `code` est à rendre à l'application cliente. `message` aide à comprendre ; il peut nommer un argument ou un contenu du modèle, jamais une valeur ni un texte cherché.

| `id` | HTTP | `code` | Situation |
|---|---|---|---|
| `invalid-request` | 400 | `0x80070057` | Demande mal formée : longueur absente, objet JSON illisible, identifiant de session trop court |
| `unauthorized` | 401 | `0x80070005` | Jeton absent ou faux |
| `unknown-session` | 404 | `0x800706BA` | Session jamais créée, quittée, supprimée après un silence, ou perdue au redémarrage du proxy |
| `unknown-document` | 404 | `0x80010108` | Document jamais ouvert, fermé, ou perdu après une panne |
| `unexpected-number` | 409 | `0x80004005` | Numéro absent ou inattendu, ou demande différente avec le dernier numéro ; le message donne le bon |
| `incompatible-version` | 409 | `0x80004005` | Version de l'adaptateur COM que le service ne garantit pas ; le message donne les deux numéros |
| `document-too-large` | 413 | `0x8007000E` | Modèle trop gros, tel quel ou une fois décompressé ou converti ; le message nomme le réglage |
| `corrupted-template` | 422 | `0x800A1401` | Modèle abîmé, ou qui n'est ni un DOCX, ni un DOTX, ni un `.doc` |
| `wrong-extension` | 422 | `0x800A141F` | Modèle dont l'`extension` donnée annonce un autre contenu, comme `dotx` pour un DOCX |
| `old-format` | 422 | `0x800A1898` | Modèle dans l'ancien format de Word (`.doc`), alors que l'`extension` donnée en annonce un récent |
| `value-too-long` | 422 | `0x800A16DE` | `ReplaceWith` de plus de 255 caractères. Un `FindText` trop long, que Word accepterait, reçoit `not-compared` |
| `unknown-save-format` | 422 | `0x800A1200` | Format que `SaveAs2` ne connaît pas |
| `unknown-export-format` | 422 | `0x80070057` | Format qu'`ExportAsFixedFormat` ne connaît pas |
| `not-a-number` | 422 | `0x800A141A` | `Copies` qui est un mot. Un texte comme `"-1"` ou `"2,5"` reçoit `not-compared` |
| `wrong-number-of-copies` | 422 | `0x800A141C` | `Copies` hors de 1 à 32767 |
| `no-page` | 422 | `0x800A1415` | Choix qui ne désigne aucune page du document. Word n'imprime alors rien, parfois sans erreur |
| `internal-error` | 500 | `0x80004005` | Erreur imprévue, notée dans le journal du proxy. L'opération a pu être appliquée |
| `not-compared` | 501 | `0x80004001` | Demande dont le résultat n'est pas garanti identique à celui de Word. Le message dit pourquoi, et le document n'a pas changé |
| `engine-failure` | 502 | `0x80004005` | Le moteur s'est arrêté ou ne répond pas. Le document est fermé |
| `too-many-documents` | 503 | `0x8007000E` | Trop de documents ouverts, toutes sessions confondues. En fermer un, puis renvoyer l'ouverture avec le numéro suivant |
| `operation-timeout` | 504 | `0x80004005` | Opération trop longue. Le document est fermé |

Quatre erreurs ne consomment pas de numéro, car la demande n'a pas atteint la session : `unauthorized`, `unknown-session`, `unexpected-number`, et `invalid-request` quand la longueur du contenu manque ou est illisible.

Comme Word, l'adaptateur COM rend `0x80010108` et `0x800706BA` directement, comme résultat de l'appel. Tout autre `code` va dans le `scode` d'une exception, dont le résultat est `0x80020009` ([relevé](compatibility-matrix.md#erreurs)), y compris ceux que Word n'emploie pas, comme `0x80004001`.

## Coupures et pannes

**Connexion coupée, ou réponse qui tarde trop** : renvoyer la dernière demande avec le même numéro, le même chemin et le même contenu, octet pour octet. Elle n'est pas appliquée deux fois et reçoit la même réponse ; si la première s'exécute encore, elle l'attend. Seuls un enregistrement et des pages à imprimer sont refaits, sans effet sur le document : le fichier a le même contenu, mais pas les mêmes octets, car il porte l'heure où il est produit. Renvoyés pendant que les premiers s'exécutent, ils peuvent donc durer deux fois plus longtemps. Une demande plus ancienne est refusée. La fin d'une session peut être renvoyée pendant dix minutes.

**Proxy injoignable** : renvoyer de même la demande pendant 30 secondes. Ensuite, l'adaptateur COM répond `0x800706BA`, comme si Word s'était arrêté, et s'arrête lui aussi. Il fait de même pour la demande de l'objet `Application`. Un réseau devenu muet ne se voit qu'après le délai d'attente d'une réponse, qui s'ajoute à ces 30 secondes.

**Panne du moteur ou opération trop longue** : le document est perdu, et ses demandes suivantes reçoivent `unknown-document`. Les autres restent ouverts, et on peut en ouvrir un nouveau aussitôt.

**Redémarrage du moteur** : tous les documents sont perdus. Les sessions restent.

**Redémarrage du proxy** : les sessions et les documents sont perdus. Leurs demandes reçoivent `unknown-session`.

## Du COM à l'API

| Appel de l'application cliente | Travail de l'adaptateur COM |
|---|---|
| demande de l'objet `Application` | créer une session, avec un nouvel identifiant |
| `Documents.Open` | lire le fichier, puis ouvrir un document avec son contenu et son extension |
| `Documents.Add` | de même, avec `method=Add`, puis nommer le document « Document1 », « Document2 », etc. |
| `Find.Execute`, depuis `Document.Content`, `Document.Range()` ou `Application.Selection` | remplacer, en disant par `object` si l'appel part de la sélection, puis rendre `found` |
| `Selection.Find.Execute`, quand `Replace` vaut `0`, ou quand `Replace` et `ReplaceWith` sont omis | chercher, puis rendre `found` |
| `Selection.HomeKey` | revenir au début, sans rien rendre : Word donne le nombre de caractères parcourus, que le moteur ne compte pas comme lui |
| `Selection.TypeText` | taper |
| `Document.SaveAs2`, `Document.ExportAsFixedFormat` | enregistrer, puis écrire le fichier |
| `Document.SaveAs` | de même ; le proxy reçoit la même demande que pour `SaveAs2` |
| `Document.Save` | rien si `Saved` vaut `True`, sauf pour un [`.doc` ouvert](compatibility-matrix.md#doc-ouvert), refusé ; sinon, comme `SaveAs2` dans le fichier ouvert |
| `Document.PrintOut` | demander les pages à imprimer, puis les envoyer à l'[imprimante](compatibility-matrix.md#impression), dont la file d'attente montre le nom du document |
| `Application.PrintOut` | de même, pour le document actif |
| `Document.Close` | fermer le document |
| `Application.Quit` | quitter |

Il envoie au proxy chaque argument donné par l'application cliente, sous son [nom dans Word](compatibility-matrix.md#arguments-de-chaque-méthode), sauf les noms de fichier et d'imprimante. C'est le proxy qui refuse ceux qui n'ont pas été comparés à Word.

Un argument omis n'arrive pas, ou arrive comme une erreur `DISP_E_PARAMNOTFOUND` (`0x80020004`). L'adaptateur COM complète alors la demande :

- `Find.Execute` : avec la [propriété](compatibility-matrix.md#arguments-omis) du même objet `Find` ;
- `Document.SaveAs2`, `Document.SaveAs` et `Document.Save` : avec `FileFormat=12`, sauf pour un [DOTX](compatibility-matrix.md#nouveau-document) ou un [`.doc`](compatibility-matrix.md#doc-ouvert) ouvert, dont Word garde le format : refuser ;
- `Document.Close` et `Application.Quit` : avec `SaveChanges=0`, si [rien ne serait perdu](compatibility-matrix.md#fermeture-sans-savechanges).

Il n'envoie pas les autres arguments omis. Il n'envoie jamais `null` : pour le proxy, c'est un argument omis, alors que Word distingue les deux ([détail](compatibility-matrix.md#valeurs-inattendues)).

L'adaptateur COM règle seul le reste :

- les chemins, l'[extension ajoutée](compatibility-matrix.md#enregistrement) à un nom de fichier qui n'en a pas, et les erreurs du poste : fichier absent, dossier absent, fichier verrouillé ([codes de Word](compatibility-matrix.md#erreurs)) ;
- un DOCX à écrire sous un nom en `.doc` : [le signaler dans son journal](compatibility-matrix.md#enregistrement), car le proxy ne reçoit pas ce nom ;
- l'[impression](compatibility-matrix.md#impression) des pages reçues : l'imprimante, la feuille, l'envoi et l'attente de sa fin ;
- une date donnée comme valeur de remplacement : en faire le [même texte que Word](compatibility-matrix.md#dates), selon les réglages du compte Windows ;
- une valeur de `TypeText` qui n'est pas un texte : rendre l'[erreur de Word](compatibility-matrix.md#valeurs-inattendues) ;
- les valeurs d'un [type jamais comparé à Word](compatibility-matrix.md#valeurs-inattendues), comme un montant ou un objet, et les dates données ailleurs : les refuser avec `0x80004001` ;
- les arguments de `Documents.Open` et de `Documents.Add`, qui ne vont pas au proxy : refuser avec `0x80004001` les valeurs qui [n'ont pas été comparées à Word](compatibility-matrix.md#ouverture) ;
- le modèle d'un [nouveau document](compatibility-matrix.md#nouveau-document), et un [`.doc` ouvert](compatibility-matrix.md#doc-ouvert) (`old_format`) : n'y laisser rien enregistrer tant que le document est ouvert ;
- les appels sans effet sur le document, comme `Visible`, `DisplayAlerts` ou `ClearFormatting` ;
- les propriétés de chaque objet `Find`, dont un argument omis [prend la valeur](compatibility-matrix.md#arguments-omis), et l'erreur d'un `Find` gardé après la fermeture de son document ;
- le signe de vie, chaque minute ;
- la fin de la session, quand l'application cliente [disparaît sans appeler `Quit`](compatibility-matrix.md#application-cliente-disparue).
