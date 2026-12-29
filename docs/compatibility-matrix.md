# Matrice de compatibilité

Ce que l'application cliente demande à Word, ce que Word répond, et ce que font à sa place l'adaptateur COM et le proxy. Relevé du 22 au 29 décembre 2026 avec Word 16.0.20625 et pywin32 312.

« Comme Word » veut dire que l'application cliente reçoit la même réponse, ou la même erreur. « Refusé » veut dire qu'elle reçoit l'erreur `0x80004001`, sans effet sur le document. C'est le sort de toute demande dont le résultat n'est pas garanti identique à celui de Word, à huit exceptions près :

- les apostrophes et guillemets droits d'une valeur [restent droits](#selon-la-valeur) ;
- [une partie de la mise en forme](#mise-en-forme-perdue-par-les-moteurs) se perd ;
- [deux réglages du fichier](#ouverture) peuvent différer ;
- un [nouveau document](#nouveau-document) n'a ni l'auteur ni les traces de son modèle que Word y met ;
- le texte d'une [date](#dates) n'a été comparé qu'avec un Windows en français ;
- [`Selection.HomeKey`](#plage-et-sélection) ne dit pas de combien la sélection a bougé ;
- le [PDF](#pdf) est jugé sur son texte, pas sur sa mise en page ;
- une [impression](#impression) a les pages de ce PDF, `PrintOut` rend la main plus tard, et une page d'un format rare sort parfois sur une autre feuille.

## En bref

L'adaptateur COM sert les applications qui ouvrent un modèle ou en tirent un nouveau document, remplissent ses repères, puis l'enregistrent en DOCX ou en PDF, ou l'impriment.

| Appel COM | Pris en charge | Écarts avec Word | Détail |
|---|---|---|---|
| Demande de l'objet `Application` | Sous le nom `PocWord.Application` et, [sur demande](../README.md#répondre-au-nom-de-word), sous celui de Word | Un nouvel objet à chaque demande, jamais celui d'une autre application | [Demande](#demande-de-wordapplication) |
| `Application.Visible`, `DisplayAlerts` | Lecture et écriture | Aucune fenêtre ne s'affiche | [Appels](#appels-de-lapplication-cliente) |
| `Application.Activate` | Oui, si `Visible` vaut `True` | Aucune fenêtre ne passe au premier plan | [Documents ouverts](#documents-ouverts) |
| `Application.Version`, `ActiveDocument` | Lecture | Aucun | [Documents ouverts](#documents-ouverts) |
| `Document.Application` | Lecture | Aucun | [Documents ouverts](#documents-ouverts) |
| `Documents.Open` | DOCX, DOTX et `.doc`, avec les 16 arguments à leurs valeurs courantes | Certains modèles sont refusés, comme ceux d'un autre format. Un `.doc` ne s'enregistre que sous un autre nom, en DOCX ou en PDF | [Ouverture](#ouverture), [`.doc` ouvert](#doc-ouvert), [modèles refusés](#modèles-refusés-à-louverture) |
| `Documents.Add` | Nouveau document d'après un DOCX, un DOTX ou un `.doc` | Refusé sans modèle, avec `NewTemplate=True`, d'après un DOTX dont Word recalculerait un champ, et d'après un `.doc` que la conversion en DOCX ne rendrait pas en entier | [Nouveau document](#nouveau-document), [modèles refusés](#modèles-refusés-à-louverture) |
| `Documents.Count`, `Item` et `For Each` ; `Document.Activate`, `Name`, `Path`, `FullName`, `ReadOnly`, `Saved` | Les documents que l'application cliente a ouverts ou créés | Un fichier ouvert sous son nom court prend son nom long | [Documents ouverts](#documents-ouverts) |
| `Find` de `Document.Content`, de `Document.Range()` ou de `Application.Selection`, ses propriétés et `Execute` | Remplacement de toutes les occurrences (`Replace=2`) d'un texte du corps | Aucune mise en forme à chercher ou à mettre. Parmi les options de recherche, seul `MatchCase` peut valoir `True` : ni mot entier, ni caractères génériques, ni recherche vers l'arrière. Un mot ordinaire demande `MatchCase` | [Remplacement](#remplacement), [plage et sélection](#plage-et-sélection) |
| `Selection.HomeKey`, `Selection.Find.Execute` sans remplacement, et `Selection.TypeText` | Retour au début du document (`Unit=6`), recherche d'un texte, une occurrence après l'autre, et saisie à sa place | `HomeKey` ne dit pas de combien la sélection a bougé. Après un remplacement, il faut souvent revenir au début. `TypeText` n'écrit qu'à la place d'un texte trouvé. `Content` et `Range()` ne cherchent pas sans remplacer | [Plage et sélection](#plage-et-sélection) |
| `Document.SaveAs2`, `SaveAs` | DOCX (`12`, `16`) et PDF (`17`) | Autres formats refusés. Une partie de la mise en forme se perd | [Enregistrement](#enregistrement), [mise en forme](#mise-en-forme-perdue-par-les-moteurs) |
| `Document.Save` | DOCX, dans le fichier du document | En lecture seule, une erreur au lieu d'une fenêtre. Refusé pour un nouveau document sans fichier, et pour un `.doc` | [`Save`](#save-et-arguments-courants), [`.doc` ouvert](#doc-ouvert) |
| `Document.ExportAsFixedFormat` | PDF (`17`) du document entier | XPS et choix de pages refusés. Le PDF de certains documents est refusé, et les lignes changent de place si une police manque | [PDF](#pdf) |
| `Application.ActivePrinter` | Lecture et écriture | Le choix ne vaut que pour cette session. Word changerait aussi l'imprimante par défaut de Windows | [Impression](#impression) |
| `Options.PrintBackground`, `Application.BackgroundPrintingStatus` | Le premier en lecture et en écriture, le second en lecture | Le premier ne change rien, et le second vaut toujours `0`. Les autres options manquent | [Impression](#impression) |
| `Document.PrintOut`, `Application.PrintOut` | Le document entier ou un choix de pages, en un ou plusieurs exemplaires | Rend la main quand Windows a reçu toutes les pages. La sélection, la page courante et l'impression dans un fichier sont refusées. De même pour un choix dans un document qui ne numérote pas ses pages de 1 à n, et pour une page plus grande que la feuille par défaut, si l'imprimante n'a pas son format | [Impression](#impression) |
| `Document.Close`, `Application.Quit` | Sans enregistrer (`SaveChanges=0`, ou omis si rien ne serait perdu) | Refusés quand Word enregistrerait, ou poserait une question à l'écran | [Fermeture](#fermeture-sans-savechanges) |
| Erreurs de ces appels | Celles de Word | Quelques codes diffèrent, et les messages sont en français | [Erreurs](#erreurs) |
| Tout le reste, dont les signets (`Bookmarks`), les champs (`Fields`) et les tableaux (`Tables`) | Non | Erreur `0x80020006`, comme pour un membre que Word n'a pas. Le [journal](../README.md#lire-le-journal) le nomme | |

## Appels de l'application cliente

72 appels pour trois patients, soit 23 par patient, plus 3 pour l'application.

| Appel | DISPID | Nature | Arguments transmis | Retour | Adaptateur COM |
|---|---|---|---|---|---|
| `Application.Visible` | 23 | écriture | `False` | | se relit : `True` n'affiche aucune fenêtre et laisse une remarque au journal, et `False` fait refuser [`Application.Activate`](#documents-ouverts), comme dans Word |
| `Application.DisplayAlerts` | 94 | écriture | `0` | | se relit, sans autre effet |
| `Application.Documents` | 6 | lecture | | `Documents` | rend toujours le même objet |
| `Documents.Open` | 19 | méthode | `FileName`, `ConfirmConversions=False`, `ReadOnly=True` (3 sur 16) | `Document` | lit le fichier et ouvre son contenu, ou rend le document [déjà ouvert](#ouverture) |
| `Document.Content` | 41 | lecture | | `Range` | rend un nouvel objet à chaque lecture |
| `Range.Find` | 262 | lecture | | `Find` | rend toujours le même objet |
| `Find.ClearFormatting` | 31 | méthode | | | sans effet : aucune mise en forme ne peut être cherchée |
| `Find.Replacement` | 25 | lecture | | `Replacement` | rend toujours le même objet |
| `Replacement.ClearFormatting` | 20 | méthode | | | sans effet, de même |
| `Find.Execute` | 444 | méthode | de `FindText` à `Replace` (11 sur 15) | booléen | remplace, avec ces 11 arguments seulement, et [complète](#arguments-omis) ceux qui sont omis |
| `Document.SaveAs2` | 568 | méthode | `FileName`, `FileFormat=12` (2 sur 17) | | écrit un DOCX (`FileFormat=12`, `16` ou omis) ou un PDF (`17`), [voir plus bas](#enregistrement) |
| `Document.ExportAsFixedFormat` | 552 | méthode | `OutputFileName`, `ExportFormat=17`, puis 12 valeurs par défaut (14 sur 15) | | écrit un PDF, avec ces 12 valeurs ou sans elles |
| `Document.Close` | 1105 | méthode | `SaveChanges=0` (1 sur 3) | | ferme sans enregistrer ; `SaveChanges` ne peut valoir que `0`, ou être [omis](#fermeture-sans-savechanges) |
| `Application.Quit` | 1105 | méthode | `SaveChanges=0` (1 sur 3) | | de même pour tous les documents, puis s'arrête |

Dans un Word démarré par COM, `Visible` vaut déjà `False` et `DisplayAlerts` déjà `0`. Word convertit ce qu'on y écrit : `Visible = -1` se relit `True`, et `DisplayAlerts = True` ou `"-1"` se relit `-1`. `DisplayAlerts` n'accepte que `0`, `-1` et `-2`. L'adaptateur COM fait de même.

Une application cliente peut aussi lire et écrire les propriétés d'un `Find` : `Text` (22), `MatchCase` (14), `MatchWholeWord` (17), `MatchWildcards` (15), `MatchSoundsLike` (16), `MatchAllWordForms` (13), `Forward` (10), `Wrap` (27), `Format` (28), et `Replacement.Text` (15). L'adaptateur COM les garde comme Word.

Elle peut enregistrer avec `Document.SaveAs` (376), l'ancien nom de `SaveAs2`. Word a donné les [mêmes documents et les mêmes réponses](findings.md#une-application-écrite-pour-word) avec les deux, quels que soient le nom, le format et le troisième argument essayés. L'adaptateur COM traite donc `SaveAs` comme `SaveAs2`, et ce que cette page dit de l'un vaut pour l'autre, sauf `CompatibilityMode`, que `SaveAs` n'a pas. Les autres arguments, comme `Password`, n'ont été essayés dans Word qu'avec `SaveAs2`.

L'application ne donne que deux arguments à `ExportAsFixedFormat` : pywin32 ajoute les valeurs par défaut lues dans la bibliothèque de types.

pywin32 trouve ces numéros dans la bibliothèque de types de Word, sans jamais appeler `GetIDsOfNames`. L'adaptateur COM décrit donc ses types lui aussi : sans cela, pywin32 lirait une méthode avant de l'appeler, recevrait l'erreur `0x800A16E6` et s'arrêterait là.

`EnsureDispatch`, aussi dans pywin32, veut une bibliothèque de types inscrite dans le registre. Celle de l'adaptateur COM ne l'est pas : l'appel échoue avec `TypeError`. Employer `Dispatch`.

Les interfaces de l'adaptateur COM ont d'[autres identifiants](adr/0006-nom-de-word-sur-demande.md) que celles de Word :

| Interface de Word | IID |
|---|---|
| `_Application` | `{00020970-0000-0000-C000-000000000046}` |
| `Documents` | `{0002096C-0000-0000-C000-000000000046}` |
| `_Document` | `{0002096B-0000-0000-C000-000000000046}` |
| `Range` | `{0002095E-0000-0000-C000-000000000046}` |
| `Find` | `{000209B0-0000-0000-C000-000000000046}` |
| `Replacement` | `{000209B1-0000-0000-C000-000000000046}` |
| `Selection` | `{00020975-0000-0000-C000-000000000046}` |
| `Options` | `{000209B7-0000-0000-C000-000000000046}` |
| Bibliothèque de types, version 8.7 | `{00020905-0000-0000-C000-000000000046}` |

### Arguments de chaque méthode

Dans l'ordre de Word, qui sert aux appels par position :

- `Documents.Open` : `FileName`, `ConfirmConversions`, `ReadOnly`, `AddToRecentFiles`, `PasswordDocument`, `PasswordTemplate`, `Revert`, `WritePasswordDocument`, `WritePasswordTemplate`, `Format`, `Encoding`, `Visible`, `OpenAndRepair`, `DocumentDirection`, `NoEncodingDialog`, `XMLTransform`.
- `Documents.Add` : `Template`, `NewTemplate`, `DocumentType`, `Visible`.
- `Find.Execute` : `FindText`, `MatchCase`, `MatchWholeWord`, `MatchWildcards`, `MatchSoundsLike`, `MatchAllWordForms`, `Forward`, `Wrap`, `Format`, `ReplaceWith`, `Replace`, `MatchKashida`, `MatchDiacritics`, `MatchAlefHamza`, `MatchControl`.
- `Document.SaveAs2` : `FileName`, `FileFormat`, `LockComments`, `Password`, `AddToRecentFiles`, `WritePassword`, `ReadOnlyRecommended`, `EmbedTrueTypeFonts`, `SaveNativePictureFormat`, `SaveFormsData`, `SaveAsAOCELetter`, `Encoding`, `InsertLineBreaks`, `AllowSubstitutions`, `LineEnding`, `AddBiDiMarks`, `CompatibilityMode`.
- `Document.SaveAs` : les mêmes, sauf `CompatibilityMode`, qui n'existe pas.
- `Document.ExportAsFixedFormat` : `OutputFileName`, `ExportFormat`, `OpenAfterExport`, `OptimizeFor`, `Range`, `From`, `To`, `Item`, `IncludeDocProps`, `KeepIRM`, `CreateBookmarks`, `DocStructureTags`, `BitmapMissingFonts`, `UseISO19005_1`, `FixedFormatExtClassPtr`.
- `Document.PrintOut` (446) : `Background`, `Append`, `Range`, `OutputFileName`, `From`, `To`, `Item`, `Copies`, `Pages`, `PageType`, `PrintToFile`, `Collate`, `ActivePrinterMacGX`, `ManualDuplexPrint`, `PrintZoomColumn`, `PrintZoomRow`, `PrintZoomPaperWidth`, `PrintZoomPaperHeight`.
- `Application.PrintOut` (448) : les mêmes, avec `FileName` après `Collate`.
- `Document.Close` et `Application.Quit` : `SaveChanges`, `OriginalFormat`, `RouteDocument`.
- `Document.Range` : `Start`, `End`.
- `Selection.HomeKey` : `Unit`, `Extend`.
- `Selection.TypeText` : `Text`.

### Demande de `Word.Application`

| Demande | Word obtenu |
|---|---|
| `Dispatch` de pywin32 | celui qui est déjà ouvert, même démarré par un autre programme ; sinon un nouveau |
| `DispatchEx` de pywin32, `CreateObject` de VBScript, `New-Object` de PowerShell | un nouveau à chaque fois |

L'adaptateur COM en donne toujours un nouveau : deux demandes ne partagent jamais une session, ni ses documents.

### Ouverture

Chaque argument de `Documents.Open` a été essayé seul, avec `FileName`. Le DOCX rempli puis enregistré est le même, à deux détails près :

- sans `ReadOnly=True`, `DocSecurity` vaut 0 au lieu de 4 dans les propriétés du fichier ;
- `Visible=False` change le mode d'affichage (`w:view`).

Dans un DOCX du proxy, `DocSecurity` vaut toujours 0 et aucun mode d'affichage n'est noté.

L'adaptateur COM accepte les valeurs essayées, et refuse les autres :

- `False` et `0` pour `ConfirmConversions` et `OpenAndRepair` ;
- `True`, `False`, `-1`, `0` et `1` pour `ReadOnly`, `AddToRecentFiles`, `Visible` et `NoEncodingDialog` ;
- les mêmes pour `Revert`, sauf `-1`, qui est une erreur (`0x800A239E`) dans Word aussi ;
- `0` pour `Format`, `Encoding` et `DocumentDirection` ;
- texte vide pour `PasswordDocument`, `PasswordTemplate`, `WritePasswordDocument`, `WritePasswordTemplate` et `XMLTransform`.

| `FileName` | Word | Adaptateur COM |
|---|---|---|
| Avec des barres obliques, comme `C:/modeles/a.docx`, avec `..`, ou suivi d'une espace ou d'un point | ouvert | comme Word |
| Relatif, comme `a.docx`, `sous\a.docx` ou `.\sous\a.docx` | cherché dans le dossier « Documents » du compte Windows, et non dans celui de l'application cliente | comme Word |
| Sans extension | modèle absent : Word n'ajoute pas `.docx` | comme Word |
| D'un fichier déjà ouvert dans ce Word, quelle que soit la casse | rend le même document, avec ses remplacements ; avec `Revert=True`, en rend un neuf et ferme l'ancien | comme Word |
| D'un fichier déjà ouvert dans ce Word sous un autre nom, comme `\\serveur\partage\a.docx` au lieu de `C:\modeles\a.docx` | rend un autre document, sans les remplacements du premier | comme Word |
| D'un fichier ouvert dans un autre Word, ou qu'un autre programme modifie | ouvert avec `ReadOnly=True` ; sinon, Word devient visible, et une fenêtre « File In Use » bloque l'application cliente | ouvert dans les deux cas |
| Vide (`""`) | n'ouvre rien, sans erreur | comme Word |
| Omis, alors que d'autres arguments sont donnés | n'ouvre rien, sans erreur | erreur `0x8002000F` |
| Entre guillemets, ou commençant par `file:///` | ouvert | refusé |
| Réduit à une extension, comme `.docx`, précédé d'une espace ou de `\\?\`, de plus de 255 caractères, ou avec `<`, `>`, `:`, `\|`, un guillemet ou une tabulation | n'ouvre rien, sans erreur | refusé |
| Avec `*` ou `?`, ou suivi d'une barre | erreur `0x800A141F`, ou modèle absent | refusé |
| Commençant par une seule barre, ou par un lecteur sans barre, comme `C:a.docx` | non comparé | refusé |

### Objets gardés trop longtemps

| Objet | Après `Document.Close` | Après `Application.Quit` |
|---|---|---|
| `Application`, `Documents` | répond | `0x800706BA` |
| `Document` | `0x80010108` | `0x800706BA` |
| `Range`, `Selection`, `Find`, `Replacement` | `0x800A16C1` | `0x800706BA` |

L'adaptateur COM répond de même. Tant que son processus n'est pas fini, Word répond encore à un appel qui suit `Quit` de très près, puis donne `0x80010108` ; l'adaptateur COM donne tout de suite `0x800706BA`. Avec Word seulement, pywin32 remplace `0x800706BA` par une `AttributeError` pour un membre dont il n'a pas encore demandé le numéro.

### Application cliente inactive

L'adaptateur COM donne signe de vie au proxy chaque minute : les documents restent utilisables après une longue pause. Il ne le peut pas pendant la veille du poste. Au-delà de dix minutes, le proxy supprime donc la session, et l'appel suivant doit recevoir `0x800706BA`. La veille n'a pas été essayée.

### Application cliente disparue

Quand l'application cliente est tuée, Word reste ouvert avec le document : il l'était encore huit minutes après. L'adaptateur COM, lui, quitte sa session, puis s'arrête, en une seconde environ :

- quand l'application cliente lâche tous ses objets sans appeler `Quit`. Un seul objet gardé, même un `Find`, suffit à garder le document ouvert ;
- quand elle est tuée ou qu'elle plante. Si elle n'avait encore rien appelé, il ne s'arrête qu'au bout de six à sept minutes.

Une application cliente peut donner un objet à un autre programme, puis s'arrêter. L'adaptateur COM reste au service de cet autre programme, à condition qu'il ait déjà fait un appel.

### Fermeture sans `SaveChanges`

Avec `DisplayAlerts = 0` :

| Document | `Document.Close()` | `Application.Quit()` | Adaptateur COM |
|---|---|---|---|
| Sans remplacement ni saisie depuis l'ouverture ou le dernier DOCX | fermé | Word quitte | comme Word |
| Modifié, ouvert en lecture seule | une fenêtre « Save As » bloque l'application cliente ; la fermer donne `0x800A1423` | une fenêtre s'ouvre ; la fermer n'enregistre rien | refusé |
| Modifié, ouvert en écriture | **enregistré dans le modèle, sans question** | une fenêtre s'ouvre ; la fermer n'enregistre rien | refusé |
| Enregistré en DOCX, puis modifié de nouveau | **enregistré dans ce DOCX, sans question** | une fenêtre s'ouvre ; la fermer n'enregistre rien | refusé |

Un PDF ne compte pas : le document reste modifié. Un document déjà fermé n'empêche pas de quitter. Après un refus, le document reste ouvert.

Word se fie à [`Saved`](#documents-ouverts), que l'application cliente peut écrire. Avec `True`, il ferme sans rien enregistrer. Avec `False`, il traite le document comme modifié, même sans remplacement : `Close()` récrit alors un fichier ouvert en écriture. L'adaptateur COM se fie lui aussi à `Saved`.

## Appels d'autres applications

Un script AutoIt et une macro enregistrée dans Word appellent d'autres membres que ceux du début de cette page, ou leur donnent d'autres arguments. Voici les réponses de Word à [ces questions](../tests/application_answers.py) ([relevé](../tests/application_answers.jsonl)). L'adaptateur COM a tous ces membres. Une macro enregistrée contient aussi [trois instructions](findings.md#une-macro-enregistrée) qui ne marchent pas avec lui.

Sauf mention contraire, un code d'erreur est ici celui de Word (`scode`), dans une exception `0x80020009`.

### Documents ouverts

| Membre | DISPID | Réponse de Word |
|---|---|---|
| `Application.Version` | 24 | `"16.0"` |
| `Application.ActiveDocument` | 3 | le document actif |
| `Application.Activate` | 385 | Word passe au premier plan, sans changer de document actif. Si `Visible` vaut `False`, l'erreur est `0x800A11F9` |
| `Documents.Count` | 2 | le nombre de documents ouverts |
| `Documents.Item`, ou `Documents(…)` | 0 | un document, par sa place ou par son nom |
| `Documents._NewEnum`, ou `For Each` | -4 | chaque document, du dernier ouvert au premier |
| `Document.Activate` | 113 | le document devient actif |
| `Document.Name`, `Path`, `FullName` | 0, 3, 29 | le nom du fichier ouvert, son dossier, et son chemin complet |
| `Document.ReadOnly` | 44 | `True` pour un document ouvert en lecture seule, ou dont le fichier est protégé en écriture |
| `Document.Saved` | 40 | `False` si un changement n'est pas enregistré |

- **Ordre** : le dernier document ouvert, ou [créé](#nouveau-document), vient en premier. Ni `Activate`, ni une réouverture, ni `SaveAs2` n'y changent rien. `Revert=True` remet le document en tête.
- **Document actif** : le dernier ouvert, créé, rouvert ou activé. S'il est fermé, c'est celui qui l'était avant lui. Un document ouvert ou créé avec `Visible=False` ne le devient pas. Quand il n'y en a aucun, l'erreur est `0x800A1098`.
- **Par sa place** : de `1` à `Count`, sinon `0x800A1735`, ou `0x800A1040` avec `1099511627776`. `1.5` et `2.5` valent `2`. Un index nul ou omis donne l'erreur `0x80020005`.
- **Par son nom** : le nom du fichier avec son extension, ou son chemin complet, sans `..` ni barre oblique ; sinon `0x800A1040`. La casse ne compte pas. Si deux documents ont le même nom, Word rend le dernier ouvert.
- **Parcours** : la liste est fixée quand `For Each` commence. Un document ouvert ensuite n'y entre pas, et un document fermé entre-temps est sauté.
- **Nom** : celui donné à l'ouverture, avec sa casse, même si c'est un nom court comme `SUIVI~1.DOC`. À la racine d'un lecteur, `Path` finit par une barre, comme `N:\`.
- **Après `SaveAs2`** : avec un DOCX, `Name`, `Path` et `FullName` sont ceux du nouveau fichier, et `ReadOnly` vaut `False`. Un PDF n'y change rien, sauf pour un [nouveau document](#nouveau-document). L'application cliente ne peut pas écrire ces quatre propriétés.
- **`Saved`** : un remplacement ou une saisie le met à `False`, un DOCX ou `Save` à `True`. Un repère absent, un texte vide à taper ou un PDF n'y changent rien. L'application cliente peut l'écrire, et la [fermeture sans `SaveChanges`](#fermeture-sans-savechanges) en dépend. Word convertit en booléen un nombre, une date, `"True"` ou `"0"`. Avec `"vrai"`, un texte vide, une valeur nulle ou une liste, le HRESULT est `0x80020005`.

L'adaptateur COM répond de même, à quatre détails près :

- il donne toujours le nom long d'un fichier, même ouvert sous son nom court. `Documents(…)` ne retrouve donc ce document que par son nom long ;
- il refuse une date ou une liste dans `Saved` ;
- `Documents` avec un index omis donne l'erreur `0x8002000F`, au lieu de `0x80020005` ;
- la description de ses types ne donne pas le numéro de `_NewEnum`. `For Each` marche tout de même avec VBScript, PowerShell et pywin32.

Pour connaître `ReadOnly` quand l'application cliente ne demande pas la lecture seule, il ouvre un instant le fichier en écriture, sans rien y écrire.

`Document.Application` (1) rend l'application qui a ouvert le document, comme dans Word. La bibliothèque Word d'AutoIt y lit l'imprimante.

### Plage et sélection

| Membre | DISPID | Réponse de Word |
|---|---|---|
| `Document.Range` | 2000 | sans argument, tout le corps, comme `Content` |
| `Find.Found` | 12 | le résultat de la dernière recherche de ce `Find`, et `False` avant la première ; une erreur n'y change rien |
| `Application.Selection` | 5 | la sélection du document actif, au début du corps d'un document ouvert ou nouveau ; `Nothing` sans document actif |
| `Selection.Find` | 262 | une recherche à partir de la sélection |
| `Selection.HomeKey` | 504 | avec `Unit=6`, ramène la sélection au début du document, et rend de combien de caractères elle a bougé, comme `-7`, ou `0` |
| `Selection.TypeText` | 507 | écrit un texte à la place de la sélection, puis place celle-ci juste après ; ne rend rien |

- **Même résultat** : avec `Replace=2`, `Range().Find` et `Selection.Find` trouvent les mêmes repères que `Content.Find`, et Word enregistre le même document. Essayé avec deux modèles et aux 48 emplacements d'un troisième, avec `Wrap=0` et `Wrap=1`, dans un document ouvert et dans un [nouveau](#nouveau-document). De même quand `Selection.Find` est réglé avant l'appel, comme dans une macro enregistrée. La sélection ne bouge pas.
- **Recherche sans remplacement** : quand `Replace` vaut `0`, ou quand `Replace` et `ReplaceWith` sont omis, `Selection.Find.Execute` ne change pas le document. Un texte trouvé devient la sélection, et la réponse est `True`. Sinon, la sélection ne bouge pas, et la réponse est `False`.
- **Recherche suivante** : celle du texte sélectionné part de sa fin. Celle d'un autre texte se limite au texte sélectionné, même avec `Replace=2`. Une fois `{{nom}}` trouvé, `nom` l'est donc aussi, mais pas un `{{prenom}}` placé plus loin. Avec `Wrap=1`, la recherche continue après le texte sélectionné, puis reprend au début du corps.
- **Saisie** : un texte tapé à la place d'un repère donne le même document que son remplacement. Essayé avec quatre valeurs, d'un ou de plusieurs paragraphes, aux 48 emplacements, sauf ceux où le proxy refuse de remplacer. Seule différence : un repère écrit de droite à gauche. La valeur prend la mise en forme du premier caractère du repère.
- **Texte tapé** : il est écrit tel quel, guillemets droits et `^` compris. `\r`, `\n` et `\r\n` commencent un nouveau paragraphe. Un texte vide ne change rien : le repère reste, et reste sélectionné. `Found` et les réglages de la recherche ne changent pas.
- **Arguments de `Range`** : Word accepte `0`, `0` puis `5`, ou une valeur vide. Une valeur nulle donne l'erreur `0x800A107A`. Lu comme une propriété, et non appelé comme une méthode, `Range` donne `0x800A16E6`.
- **Réglages** : `Selection.Find` les garde d'un appel à l'autre, d'un document à l'autre, et même quand tout est fermé. `Content.Find` n'en tient pas compte. Après un `Execute` qui réussit, Word remet pourtant `MatchWholeWord` et `Format` à `False`, et `Wrap` à `0`. Partie d'un texte trouvé, une recherche garde toutefois `Wrap=1` tant qu'elle n'a pas atteint la fin du corps.
- **Objet gardé** : une `Selection` ou son `Find` agit sur le document où l'application cliente l'a lu, même si un autre est devenu actif. Une fois ce document fermé, l'erreur est `0x800A16C1`.

L'adaptateur COM répond de même. Il refuse tout argument donné à `Range`, même vide, et les mêmes recherches que depuis `Content`, comme celles avec `Wrap=2`, `MatchWholeWord=True` ou `Format=True`. Un refus laisse ces réglages tels quels.

Avec la sélection, il diffère de Word sur ces points :

- `HomeKey` rend une valeur vide : le moteur ne compte pas les caractères comme Word. `Unit` ne peut valoir que `6`, et `Extend` que `0`, sauf s'il est omis ;
- `Replace=2` et `Wrap=1` sont refusés quand la sélection n'est pas au début du document ;
- un remplacement qui change alors le document, par `Content.Find` par exemple, fait perdre la place de la sélection. Toute recherche et toute saisie sont alors refusées jusqu'au prochain `HomeKey` ;
- un repère qu'on ne pourrait pas remplacer par un nom, à cause de son [emplacement](#selon-lemplacement-du-repère), n'est pas cherché non plus : refusé. De même pour un texte qui en chevauche un autre semblable, comme le second `[[` de `[[[` ;
- un repère masqué dans le seul affichage Web (`w:webHidden`), même en partie, est refusé, car les moteurs ignorent ce réglage. Word le remplace avec `Content`, mais ne le trouve pas avec la sélection. Si un style du modèle a ce réglage, tout repère est refusé ;
- `TypeText` n'écrit qu'à la place d'un texte trouvé : au début du document, ou deux fois de suite, il est refusé. Il l'est aussi pour une valeur que le proxy n'écrirait pas à cet emplacement en remplaçant ;
- il est refusé si le repère est écrit de droite à gauche, ou porte un réglage de police pour l'arabe, l'hébreu ou les langues d'Asie (`w:rtl`, `w:cs`, `w:hint`), que Word retire du texte tapé ;
- il est refusé au-delà de 32 767 caractères, mesurés [en UTF-16](#selon-la-valeur) : avec un de plus, Word n'écrit rien, sans le dire ;
- `HomeKey`, `TypeText` et `Find` sont les seuls membres de `Selection`. Les autres, comme `TypeParagraph`, donnent l'erreur `0x80020006`, et le journal les nomme.

### `Save` et arguments courants

| Appel | Word |
|---|---|
| `Document.Save` (108) | enregistre dans le fichier `FullName` le même DOCX que `SaveAs2` ; n'écrit rien si `Saved` vaut `True` |
| Le même, si `ReadOnly` vaut `True` | une fenêtre « Save As » bloque l'application cliente, même sans changement ; la fermer donne `0x800A1423` |
| `Close(0, OriginalFormat)` | sans effet avec `0`, `1`, `2`, `False` ou une valeur vide ; `0x800A1018` avec `12` ou `True` ; `0x800A107A` avec une valeur nulle ou un texte |
| `Close(0, …, RouteDocument)` | sans effet avec toutes ces valeurs |
| `Quit(0, 0)`, `Quit(0, 1, False)`, `Quit(0, 2, True)` | comme `Quit(0)` |
| `SaveAs2` et `SaveAs`, `AddToRecentFiles` | mêmes DOCX et PDF avec `True`, `False`, `0`, `1` et `-1` |
| `SaveAs2`, `CompatibilityMode` | même DOCX avec `0` ou avec le mode du modèle, un autre sinon |
| `ExportAsFixedFormat`, `IncludeDocProps` | avec `True`, le PDF garde le titre, le sujet, l'auteur et les mots-clés, comme avec `SaveAs2` ; avec `False`, il n'en a aucun |

Le mode de compatibilité d'un modèle qui n'en dit rien est `12`, celui de Word 2007. Celui d'un `.doc` est `11`. `65535` vaut `15`, celui de Word 2013 et des suivants. Essayé avec les modes 11, 12, 14 et 15, et avec `FileFormat` à `12` et à `16`.

L'adaptateur COM répond de même, mais sans ouvrir de fenêtre : en lecture seule, `Save` donne aussitôt l'erreur `0x800A1423`. `Save` ne touche au fichier qu'une fois le document reçu en entier : si le service s'arrête pendant l'appel, le fichier reste tel qu'il était. Sont refusés :

- `OriginalFormat`, sauf omis ou égal à `0`, `1` ou `2` ;
- `RouteDocument`, sauf omis ou égal à `True` ou `False` ;
- `CompatibilityMode`, sauf omis, égal à `0` ou, pour un DOCX, au mode du modèle. Avec un PDF, Word n'a pas été interrogé.

### Nouveau document

`Documents.Add` (14) crée un document d'après un DOTX, un DOCX ou un `.doc`, l'ancien format de Word (97 à 2003). `Documents.Open` d'un DOTX, lui, ouvre le DOTX lui-même, sous son nom.

- **Nom** : « Document1 », puis « Document2 », etc., dans `Name` comme dans `FullName`. Une erreur ne prend pas de numéro.
- **Fichier** : aucun. `Path` est vide, `ReadOnly` vaut `False` et `Saved` vaut `True`.
- **Après `SaveAs2` en DOCX** : c'est un document comme un autre, avec son fichier. Word en fait un document, et non un modèle, même sans `FileFormat`. D'après un `.doc` aussi, il écrit un DOCX.
- **Après un PDF** : un document encore sans fichier perd son nom. `Name` et `FullName` sont vides, et `Documents("")` donne l'erreur `0x800A1040`.
- **Modèle protégé** : tant que le document est ouvert, même enregistré ailleurs, ni lui ni un autre ne peut écrire un DOCX ou un PDF dans son DOTX. L'erreur est celle du fichier d'un [autre document ouvert](#erreurs).

L'adaptateur COM répond de même, sauf dans ces cas :

| Appel | Word | Adaptateur COM |
|---|---|---|
| `Documents.Add` sans modèle, ou avec un nom vide (`""`) | crée un document vide | refusé |
| Avec `NewTemplate=True` | crée un modèle, « Template1 » | refusé |
| Avec `DocumentType=2` | rend un objet qui n'est pas un document | refusé |
| Avec `DocumentType` à `1`, à `-1` ou nul | crée le document, comme avec `0` | refusé |
| Avec un modèle nommé sans son dossier | erreur `0x800A1436` | refusé |
| Avec un nom de modèle entre guillemets ou sans extension | crée le document | refusé |
| D'après un modèle ouvert comme document | en copie aussi les changements qui ne sont pas enregistrés | refusé |
| D'après un DOCM ou un DOTM | crée le document | [refusé](#modèles-refusés-à-louverture) |
| D'après un DOTX qui contient un champ comme `AUTHOR` ou `REF` | met le champ à jour | [refusé](#modèles-refusés-à-louverture) |
| `Save`, ou `SaveAs2` sans nom, sur un document sans fichier | non demandé : Word aurait pu écrire dans le dossier « Documents » | refusé |
| `Close()` ou `Quit()`, avec un tel document modifié | de même | refusé |
| Enregistrer dans le DOCX d'où vient le document | accepté | erreur `0x800A1421`, comme pour un DOTX |
| `Documents.Open` de ce DOTX ou de ce DOCX, tant que le document est ouvert | non demandé | refusé |
| Sur un DOTX ouvert, `SaveAs2` sans `FileFormat`, ou `Save` après un changement | enregistre un DOTX | refusé ; DOCX avec `FileFormat=12` ou `16`, comme Word, même dans ce DOTX |

Rempli puis enregistré en DOCX, un nouveau document a le même texte que son modèle rempli avec `Documents.Open`. Il en va de même pour un DOTX ouvert et le DOCX de même contenu. Seuls changent :

- **Révision et date de création, avec `Documents.Add`** : la première révision, et le moment présent.
- **Auteur, avec `Documents.Add`** : celui du modèle disparaît, du PDF aussi. Word met son utilisateur à la place, l'adaptateur moteur ne met rien. Titre, sujet et mots-clés restent.
- **Traces du DOTX, dans Word seulement** : son nom, un réglage de coupure des mots et, avec `Documents.Add`, son chemin.
- **Zones de texte, dans Word seulement** : avec `Documents.Add`, elles sont écrites dans l'ancien format, avec le même texte.

### `.doc` ouvert

`Documents.Open` ouvre aussi un `.doc`, l'ancien format de Word (97 à 2003), et fait les mêmes [refus](#modèles-refusés-à-louverture) que `Documents.Add`. Le service lit ce format mais ne l'écrit pas : l'adaptateur COM ne change donc jamais ce fichier. Word, lui, garde l'ancien format tant qu'aucun autre n'est demandé.

| Sur un `.doc` ouvert | Word | Adaptateur COM |
|---|---|---|
| `SaveAs2` sous un autre nom, avec `FileFormat` à `12`, `16` ou `17` | un DOCX ou un PDF | comme Word |
| `ExportAsFixedFormat` sous un autre nom | un PDF | comme Word |
| `Save`, même si `Saved` vaut `True` | réécrit le fichier dans l'ancien format | refusé |
| `SaveAs2` ou `SaveAs`, sans `FileFormat` ou avec `0` | écrit l'ancien format ; erreur `0x800A1896` sous un nom en `.docx` | refusé |
| `SaveAs2` dans ce fichier, avec `12` ou `16` | y met un DOCX | refusé |
| `SaveAs2` et `ExportAsFixedFormat` dans ce fichier, en PDF | erreurs `0x800A1066` et `0x80004005` | comme Word |

Une fois enregistré en DOCX, c'est un document comme un autre, dans son nouveau fichier : `Save`, ou `SaveAs2` sans `FileFormat`, y met un DOCX. Mais, tant qu'il est ouvert, ni lui ni un autre document ne peut remplacer le `.doc` ; Word n'a pas été interrogé sur ce cas. Après un PDF, rien ne change.

Un DOCX nommé en `.doc`, comme [ceux du service](#enregistrement), s'ouvre et s'enregistre comme tout autre DOCX, dans Word aussi.

## Erreurs

| Situation | HRESULT | Code de Word (`scode`) | Adaptateur COM |
|---|---|---|---|
| Modèle absent | `0x80020009` | `0x800A1436` | comme Word |
| Modèle verrouillé par un autre programme | `0x80020009` | `0x800A1551` | comme Word |
| Modèle que ce compte n'a pas le droit de lire | `0x80020009` | `0x800A17AA` | comme Word |
| `Documents.Open` d'un dossier | `0x80020009` | `0x800A154F` | comme Word |
| `Documents.Add` d'un dossier | `0x80020009` | `0x800A1436` | refusé, comme tout modèle sans extension |
| Modèle qui n'est ni un DOCX, ni un DOTX, ni un `.doc`, ou dont le corps est tronqué ou contient une DTD | `0x80020009` | `0x800A1401` | comme Word |
| Classeur, archive tronquée, ou DOCX dont une partie est absente, illisible ou en double, ou dont les styles contiennent une DTD | `0x80020009` | `0x800A16A0` | `0x800A1401` |
| `Documents.Add` d'un modèle abîmé | `0x80020009` | `0x800A13E9` | `0x800A1401` |
| `Documents.Add` d'un `.doc` tronqué | `0x80020009` | `0x800A141F` | `0x800A1401` |
| Modèle dont l'extension annonce un autre contenu : `.docx`, `.dotx`, `.docm` ou `.dotm` | `0x80020009` | `0x800A141F` | comme Word |
| La même, sur un `.doc` | `0x80020009` | `0x800A1898` | comme Word |
| Remplacement dans un document protégé contre les modifications | `0x80020009` | `0x800A11FD` | modèle refusé dès l'ouverture |
| Imprimante inconnue écrite dans `ActivePrinter` | `0x80020009` | `0x800A1460` | comme Word |
| Nombre écrit dans `ActivePrinter` | `0x80020005` | | comme Word |
| `PrintOut` d'un document ouvert avec `Visible=False`, ou de `Application` sans document ouvert | `0x80020009` | `0x800A11FD` | comme Word |
| `Copies` hors de 1 à 32767 | `0x80020009` | `0x800A141C` | comme Word |
| `Copies` qui est un mot | `0x80020009` | `0x800A141A` | comme Word |
| Choix de pages vide, ou sans aucun chiffre | `0x80020009` | `0x800A1415` | comme Word |
| DOCX vers un dossier absent, ou sous un nom vide (`""`) ou avec `<`, `>`, `:`, `\|`, `?` ou `*` | `0x80020009` | `0x800A1420` | comme Word |
| DOCX sous un nom réduit à une extension, comme `.docx`, ou avec un guillemet ou une tabulation | `0x80020009` | `0x800A1066` | `0x800A1420` |
| DOCX sous un nom de plus de 255 caractères | `0x80020009` | `0x800A2391` | `0x800A1420` |
| DOCX dans un dossier interdit en écriture | `0x80020009` | `0x800A1424` | comme Word |
| DOCX vers un lecteur absent | `0x80020009` | `0x800A1424` | `0x800A1420` |
| DOCX sur un fichier verrouillé | `0x80020009` | `0x800A14E9` | comme Word |
| DOCX sur le fichier d'un autre document ouvert, ou sur le DOTX d'un [nouveau document](#nouveau-document) | `0x80020009` | `0x800A1421` | comme Word |
| DOCX sur un fichier en lecture seule | `0x80020009` | `0x800A1423` | comme Word |
| DOCX sans nom, ou sur le fichier ouvert, d'un document en lecture seule | `0x80020009` | `0x800A1423` | comme Word |
| PDF, avec `SaveAs2` : toutes les erreurs de fichier ci-dessus, ou nom omis | `0x80020009` | `0x800A1066`, mais `0x800A2391` au-delà de 255 caractères | toujours `0x800A1066` |
| PDF, avec `ExportAsFixedFormat` : toutes les erreurs de fichier ci-dessus | `0x80020009` | `0x80004005` | comme Word |
| Format inconnu de `SaveAs2` : 27 à 32767, sauf 28 et 101 | `0x80020009` | `0x800A1200` | comme Word |
| Format 28 ou 101 de `SaveAs2` | `0x80020009` | `0x800A1066` | refusé |
| Format de `SaveAs2` inférieur à -1 ou supérieur à 32767 | `0x80020009` | `0x800A239E` | refusé |
| Format de `ExportAsFixedFormat` autre que 17 et 18 | `0x80020009` | `0x80070057` | comme Word |
| Valeur de remplacement de 256 caractères | `0x80020009` | `0x800A16DE` | comme Word |
| `^` en fin de valeur ou suivi d'une espace | `0x80020009` | `0x800A15F8` | refusé |
| Document déjà fermé | `0x80010108` | | comme Word |
| `Range`, `Selection`, `Find` ou `Replacement` gardé après la fermeture de son document | `0x80020009` | `0x800A16C1` | comme Word |
| Word déjà quitté | `0x800706BA` | | comme Word |
| Membre ou argument inconnu | `0x80020006` | | comme Word |
| Numéro inconnu, ou écriture d'une propriété en lecture seule | `0x80020003` | | comme Word |
| `Documents.Open` sans argument, argument obligatoire d'`ExportAsFixedFormat` omis, ou propriété écrite sans valeur | `0x8002000F` | | comme Word |
| Argument de trop, ou moins de deux arguments donnés à `ExportAsFixedFormat` | `0x8002000E` | | comme Word |
| Propriété lue avec un argument, comme `Visible` ou `Content` | `0x80020011` | | comme Word |
| `Application.Documents` lu avec un argument, si l'appel ne demande pas aussi une méthode | `0x80020009` | `0x800A16E6` | comme Word |
| `ActiveDocument` sans document actif | `0x80020009` | `0x800A1098` | comme Word |
| `Application.Activate` alors que `Visible` vaut `False` | `0x80020009` | `0x800A11F9` | comme Word |
| `Documents(index)`, place hors limites ou valeur vide | `0x80020009` | `0x800A1735` | comme Word |
| `Documents(index)`, nom d'un document qui n'est pas ouvert | `0x80020009` | `0x800A1040` | comme Word |
| `Documents(index)`, valeur nulle ou omise | `0x80020009` | `0x80020005` | comme Word pour une valeur nulle ; `0x8002000F` si elle est omise |
| Propriété impossible à convertir, comme `Find.MatchCase = "abc"` ou `Visible = None` | `0x80020005` | | comme Word |
| Nombre trop grand pour la propriété, comme `DisplayAlerts = 2**40` | `0x8002000A` | | comme Word |
| Argument impossible à convertir, comme `Find.Execute(MatchCase="abc")` | `0x80020009` | `0x80020005` | comme Word |
| Date hors des années 100 à 9999, dans `Replacement.Text` | `0x80070057` | | comme Word |
| La même, dans `ReplaceWith` | `0x80020009` | `0x80070057` | comme Word |
| Propriété hors limites, comme `DisplayAlerts = 5` | `0x80020009` | `0x800A16D3` | comme Word |
| `Find.Wrap` autre que `0`, `1` et `2` | `0x80020009` | `0x800A1200` | comme Word |
| Méthode lue comme une propriété | `0x80020009` | `0x800A16E6` | comme Word |
| Propriété appelée comme une méthode | `0x80020009` | `0x800A16E7` | comme Word |

Les erreurs que Word n'a pas, comme une panne du moteur, arrivent avec le code que donne [le proxy](api.md#erreurs).

Quand une demande a deux erreurs, Word donne d'abord celle du document fermé, puis celle du format inconnu, puis celle du dossier absent. Une valeur trop longue est une erreur même si le repère est absent. Un nom de membre s'écrit sans respecter la casse. L'adaptateur COM fait de même. pywin32 fait de `0x80020006` une `AttributeError`.

Une erreur `0x80020009` porte aussi la source « Microsoft Word » et un message, comme `String parameter too long.` pour une valeur trop longue. Celle du format d'export inconnu n'a ni l'un ni l'autre. Ces messages viennent d'un Word en anglais : l'adaptateur COM donne les siens ou ceux du proxy, en français.

Pour un fichier d'un partage réseau, nommé `\\serveur\partage\…` ou par la lettre d'un lecteur réseau, Word donne parfois un autre code. L'adaptateur COM aussi :

| Situation | Sur le poste | Sur un partage |
|---|---|---|
| Modèle absent, ou dossier ou partage absent | `0x800A1436` | `0x800A1066` |
| Modèle verrouillé par un autre programme | `0x800A1551` | `0x800A1066` |
| Modèle que ce compte n'a pas le droit de lire | `0x800A17AA` | `0x800A1066` |
| `Documents.Open` d'un dossier | `0x800A154F` | `0x800A1436` |
| DOCX dans un dossier interdit en écriture | `0x800A1424` | `0x800A1771` |
| DOCX sur un fichier en lecture seule | `0x800A1423` | `0x800A1771` |
| DOCX sur un fichier verrouillé | `0x800A14E9` | `0x800A1551` |

`Documents.Add` y donne toujours `0x800A1436` pour un modèle qu'il ne peut pas lire.

Un DOCX enregistré, par son nom de partage, sur un fichier ouvert sous son nom du poste reçoit aussi `0x800A1551`. L'inverse n'a pas été comparé : l'adaptateur COM donne l'erreur d'un fichier verrouillé.

Ne sont pas des erreurs : un fichier de sortie existant est écrasé, et un repère absent donne `False`. Un modèle vide, de 0 octet, s'ouvre dans Word comme un document vide ; le proxy le refuse, avec `0x800A1401`.

Word refuse aussi quelques écritures rares d'une partie en double : `word/%64ocument.xml`, un point ou une espace à la fin du nom, ou un dossier du même nom. Le proxy ouvre alors le modèle, et rend le même texte que sans ce double.

### Valeurs inattendues

Relevé en donnant à chaque argument des valeurs vides ou d'un autre type. Word ne confond pas un argument omis, une valeur vide (`VT_EMPTY`), comme une variable VBScript jamais remplie ou le `$null` de PowerShell, et une valeur nulle (`VT_NULL`), comme le `None` de pywin32.

| Argument | Valeur | Word | Adaptateur COM |
|---|---|---|---|
| Propriété de `Find` ou de `Replacement`, et argument correspondant d'`Execute` | vide, ou d'un autre type | convertie | comme Word ; la valeur obtenue suit ensuite les règles du [remplacement](#remplacement) |
| | nulle, ou impossible à convertir | [erreur](#erreurs) | comme Word |
| `Replace` | vide, `0` ou `False` | le texte est trouvé, mais pas remplacé | refusé, sauf `0` avec la [sélection](#plage-et-sélection) |
| | autre nombre, ou `True` | remplacé | refusé, sauf `2` |
| | nulle, ou impossible à convertir | erreur `0x800A107A` | refusé |
| `Unit` de `HomeKey` | `5`, ou omis | va au début de la ligne | refusé |
| | `6.4` ou `"6"` | convertie : va au début du document | refusé |
| | vide, `0` ou `99` | erreur `0x800A1018` | refusé |
| | nulle, ou impossible à convertir | erreur `0x800A107A` | refusé |
| `Extend` de `HomeKey` | `1` | sélectionne ce qui précède la sélection | refusé |
| | vide | va au début, comme s'il était omis | refusé |
| | nulle, ou impossible à convertir | erreur `0x800A107A` | refusé |
| `Text` de `TypeText` | vide, nulle, ou d'un autre type qu'un texte, même une date | erreur `0x80020005`, directement | comme Word |
| | `""`, même envoyé comme un texte sans adresse (`BSTR` nul), à la façon de Delphi et de VB6 | n'écrit rien, sans erreur | comme Word |
| | omis par `DISP_E_PARAMNOTFOUND` | n'écrit rien, sans erreur | erreur `0x8002000F` |
| | aucun argument | erreur `0x8002000F`, directement | erreur `0x8002000E` |
| | deux arguments | erreur `0x80020005`, directement | erreur `0x8002000E` |
| `FileFormat` | vide, nulle ou `-1` | DOCX | refusé |
| | texte, même `"12"` | erreur `0x80020005`, directement | refusé |
| `ExportFormat` | d'un autre type | convertie : `"17"` donne un PDF | comme Word |
| `SaveChanges`, document sans modification | vide, `-1`, `True` ou `"0"` | fermé | refusé |
| | nulle, ou impossible à convertir | erreur `0x800A107A` | refusé |
| | autre nombre | erreur `0x800A1018` | refusé |
| `FileName`, et `Template` de `Documents.Add` | vide, nulle ou d'un autre type | erreur `0x80020005`, directement | comme Word |
| `OutputFileName` | nulle | erreur `0x80020005`, directement | comme Word |
| | vide | erreur `0x80004005`, comme pour un nom vide (`""`) | comme Word |
| | nombre | convertie : `12` écrit `12.pdf` | comme Word |
| Autres arguments de `Documents.Open`, de `Documents.Add` et de `SaveAs2` | vide, nulle ou d'un autre type | acceptée ou non, selon l'argument | refusé |
| `ReplaceWith`, `Replacement.Text` | date | [convertie en texte](#dates) | comme Word |
| Tous les autres | date | parfois convertie | refusé |
| Tous | montant, liste, objet, erreur d'une cellule Excel | parfois convertie | refusé |

Une valeur est convertie ainsi :

- en texte, `12` devient « 12 », `1.5` devient « 1,5 » avec un Windows en français, et `True` devient « -1 », ou « True » dans une propriété ;
- en booléen, tout nombre autre que `0` vaut `True`, tout comme `"True"` et `"12"` ;
- en nombre, `1.5` vaut `2`, et `" 1 "` vaut `1`.

`TypeText` ne convertit rien, mais Word décrit son argument comme un texte, et l'adaptateur COM aussi. pywin32 y change donc lui-même toute valeur en texte avant l'appel : `12` en « 12 », `8.5` en « 8.5 » et `None` en « None ».

L'adaptateur COM refuse aussi les nombres d'un type jamais comparé : octet, simple précision, entier sans signe.

### Dates

Une date donnée comme valeur de remplacement devient un texte : celui que donne Windows (`VarBstrFromDate`) avec les réglages régionaux du compte. Word ne tient pas compte de la langue que l'application cliente annonce. L'adaptateur COM demande ce texte à Windows, et n'envoie que lui au proxy. Avec un Windows en français :

| Date | Texte dans le document |
|---|---|
| 23 décembre 2026, sans heure ou à minuit | `23/12/2026` |
| 23 décembre 2026, 14 h 30 | `23/12/2026 14:30:00` |
| 14 h 30, sans jour | `14:30:00` |
| Avec une fraction de seconde | arrondie : 23:59:59,6 donne le lendemain, sans heure |
| Zéro, comme une variable `Date` de VBA jamais remplie | `00:00:00` |
| Hors des années 100 à 9999 | [erreur](#erreurs) |

Une date qui n'est pas un nombre (`NaN`) est refusée. Sur ARM64, Windows et Word en font `00:00:00`. Sur x64, Windows en fait un texte sans aucun sens, `01/01/0 0-6699:0-14:0-8`, et Word n'y a pas été essayé.

Limites : les réponses de Word n'ont été relevées qu'avec un Windows tout en français et ses formats d'origine. Ni une autre langue, ni un format changé dans les réglages, ni un compte réglé autrement que le système n'ont été essayés.

## Remplacement

Les tests comparent le résultat du proxy à celui de Word pour six valeurs à 48 emplacements : texte, style, retrait, alignement, mise en forme, révisions, liens, champs et contrôles de contenu ([relevé](../tests/word_layout.jsonl)). Ils font de même pour les caractères que Word trouve quand il en cherche un autre ([relevé](../tests/word_lookalikes.json)).

### Selon l'emplacement du repère

| Emplacement | Word, `Document.Content.Find` | Proxy |
|---|---|---|
| Corps, tableau imbriqué, repère à cheval sur plusieurs mises en forme ou sur un signet | remplacé, avec la mise en forme du premier caractère | comme Word |
| Lien | remplacé, et tous les paragraphes de la valeur restent dans le lien | comme Word ; refusé dans un contrôle de contenu placé dans le lien et, avec Euro-Office, si le lien contient un signet |
| Champ | remplacé, et tous les paragraphes de la valeur restent dans le champ | comme Word |
| Date du jour (`DATE`, `TIME`) | `False` : à l'ouverture, Word a déjà mis la date du jour à la place du repère | refusé : dès [l'ouverture](#modèles-refusés-à-louverture) pour un repère comme `{{nom}}`, à la recherche pour un mot comme `NOM` |
| Juste après un champ | remplacé | refusé |
| Contrôle de contenu dans un paragraphe | remplacé ; une valeur vide laisse cinq espaces ; après le premier paragraphe, la suite de la valeur sort du contrôle | comme Word, sauf ces deux sortes de valeurs, ou si le contrôle contient aussi un champ : refusé |
| Contrôle de contenu autour d'un paragraphe ou plus | remplacé ; une valeur vide laisse cinq espaces | comme Word, sauf valeur vide : refusé |
| Texte d'attente d'un contrôle de contenu | remplacé | refusé |
| Liste déroulante, contrôle verrouillé | `True`, mais texte inchangé | refusé |
| Insertion suivie | remplacé, et la valeur sort de la révision | comme Word, sauf repère surligné : refusé |
| Suppression suivie | remplacé, et la valeur n'est plus supprimée | comme Word |
| Repère coupé par une suppression suivie ou par un champ, code d'un champ | `False`, laissé tel quel | comme Word |
| En-tête, pied de page, note, zone de texte | `False`, laissé tel quel | comme Word |
| Formule | `False`, laissé tel quel | comme Word, sauf si le repère se trouve aussi ailleurs dans le corps : refusé |
| Après une formule, dans le même paragraphe | remplacé | refusé |
| Texte masqué, bord d'un lien ou d'un contrôle de contenu | `False`, laissé tel quel | refusé |

Avec la [sélection](#plage-et-sélection), seul compte le paragraphe du repère trouvé. Le même repère placé dans un autre paragraphe, comme dans une formule, ne fait rien refuser.

### Selon la valeur

| Valeur | Word | Proxy |
|---|---|---|
| Vide | repère supprimé | comme Word |
| `^p` ou retour chariot (`\r`) | nouveau paragraphe, de même style, retrait et alignement | comme Word |
| `^&` | texte trouvé, dont chaque caractère garde sa mise en forme et ses révisions | comme Word si le repère est d'un seul morceau, sans révision, espace, apostrophe ni trait d'union, et si la casse est respectée ; sinon refusé |
| `^^` | `^` | comme Word |
| `^t`, `^l`, `^s`, `^x`, `^13`, `^0233` | tabulation, saut de ligne, espace insécable, U+200C, nouveau paragraphe, `é` | refusé, comme tout autre code |
| Apostrophe et guillemets droits | deviennent typographiques (`D’Angelo`) | **conservés** : la valeur reste exacte |
| Tabulation, saut de ligne de Word (`\v`) | tabulation, saut de ligne | comme Word |
| `\n` | caractère brut, sans nouvelle ligne | comme Word |
| Plus de 255 caractères | erreur | comme Word |

Word mesure la valeur avant de l'interpréter : `^p` compte pour deux caractères. Il la mesure en UTF-16 : un emoji compte aussi pour deux.

### Selon le texte cherché

| Texte cherché | Word | Proxy |
|---|---|---|
| Avec `MatchCase` | casse respectée | comme Word |
| Sans `MatchCase`, texte qui commence par un symbole, comme `{{Nom}}` | toutes les casses, valeur exacte | comme Word |
| Sans `MatchCase`, mot ordinaire | toutes les casses, et la valeur s'adapte (`NOM` devient `DUPONT`) | refusé |
| Espace | trouve aussi l'espace insécable et U+2005 | comme Word |
| Apostrophe droite | trouve aussi `‘` et `’` | comme Word |
| `Ş`, `ş`, `Ţ`, `ţ`, avec une cédille | trouvent aussi `Ș`, `ș`, `Ț`, `ț`, avec une virgule | comme Word |
| Trait d'union | trouve aussi le trait d'union insécable de Word (`w:noBreakHyphen`), mais pas U+2011 | comme Word |
| Guillemet droit | trouve `«` et `»`, et parfois `“`, `”` et `„` | refusé |
| Texte séparé dans le document par un caractère invisible | trouvé ou non, selon le caractère | refusé ; de même quand un tel caractère, ou un accent séparé de sa lettre, touche le repère |
| Texte qui pourrait se trouver dans une date du corps (`DATE`, `TIME`), comme `2026`, `mars` ou `NOM` | cherché dans la date du jour | refusé |
| Plus de 255 caractères | accepté | refusé |
| Code `^`, tabulation, saut de ligne, trait d'union insécable U+2011, autre alphabet que le latin | non comparé | refusé |

Une recherche sans `MatchCase` est acceptée si le texte commence par l'un de ces symboles : `{ } [ ] ( ) < > « » “ ” ‘ ’ ' # $ % @ _ * & + = / \ | ~ . , ; : ! ? § ° € -`. Il ne doit contenir ni `µ`, ni `İ`, ni `ſ`.

Une espace, une apostrophe et un trait d'union trouvent les mêmes caractères au bord du texte cherché qu'au milieu.

Le proxy ne connaît pas la date que Word affiche. Il considère qu'elle peut contenir tous les caractères, sauf `{ } [ ] < > « » # $ % @ _ | ~ = * &`. Un repère comme `{{nom}}` ou `NOM_CLIENT` est donc accepté, sauf si une date est collée à ces mêmes signes, comme dans `{{12 mars 2024}}`. Un texte sans aucun de ces signes, comme `NOM` ou `JJ/MM/AAAA`, est refusé dès que le corps contient une date, même loin d'elle.

### Selon `Wrap`

| Valeur | Word | Proxy |
|---|---|---|
| `0` | s'arrête à la fin de la plage | comme Word |
| `1` | continue au-delà de la plage | comme Word, donc comme avec `0` : la plage est tout le corps du document, et rien ne reste au-delà. Refusé si la [sélection](#plage-et-sélection) d'où part la recherche n'est pas au début |
| `2` | non comparé : Word peut poser une question à l'écran | refusé |

Le relevé remplit deux modèles avec `Wrap=1` et `FileFormat=16`, puis avec `0` et `12`. Word trouve les mêmes repères et écrit les mêmes documents, aux identifiants aléatoires près.

### Arguments omis

Relevé en omettant un argument de `Find.Execute` à la fois, puis plusieurs ensemble. Dans les essais, `nom` est le texte cherché, sauf mention contraire. Pour le proxy, un argument est omis s'il est absent de la demande ou s'il vaut `null`.

| Argument omis | Équivaut dans Word à | Essai | Proxy |
|---|---|---|---|
| `FindText` | texte vide | rien n'est trouvé | refusé |
| `MatchCase` | `False` | `nom Nom NOM` donne `dupont Dupont DUPONT`, et trois repères `{{nom}} {{Nom}} {{NOM}}` donnent trois fois `dupont` | comme Word pour un repère ; refusé pour un [mot ordinaire](#selon-le-texte-cherché) |
| `MatchWholeWord` | `False` | `nom` est aussi trouvé dans `prenom` | comme Word |
| `MatchWildcards` | `False` | `n?m` ne trouve pas `nam` | comme Word |
| `MatchSoundsLike` | `False` | `there` ne trouve pas `their` | comme Word |
| `MatchAllWordForms` | `False` | `go` ne trouve pas `went` | comme Word |
| `Forward` | `True` | avec `Replace=1`, la première occurrence est remplacée, et non la dernière | comme Word |
| `Wrap` | `0` | cherché dans le deuxième paragraphe, `nom` n'est pas remplacé dans les autres | comme Word |
| `Format` | `False` | c'est la valeur de `Format` lue sur un objet neuf | comme Word |
| `ReplaceWith` | texte vide | l'occurrence est supprimée | comme Word |
| `Replace` | `1`, ou `0` si `ReplaceWith` est omis aussi | seule la première occurrence est remplacée, ou aucune | refusé, sauf pour chercher avec la [sélection](#plage-et-sélection) sans rien remplacer |

**Un argument omis prend en fait la valeur de la propriété du même objet `Find`.** Le tableau donne donc les valeurs d'un objet neuf. `MatchCase=True` compte encore s'il a été réglé avant l'appel, ou donné à l'appel précédent. `Format` vaut `True` si l'application cliente a réglé une mise en forme à chercher. Un même `Range` rend toujours le même `Find`, mais `Document.Content` rend un nouveau `Range`, donc un `Find` neuf, à chaque lecture.

Le proxy traite chaque demande comme venant d'un objet neuf. L'adaptateur COM retient donc ces propriétés, et les envoie toutes à chaque appel :

| Propriété de `Find` | Argument | Valeur d'un objet neuf |
|---|---|---|
| `Text` | `FindText` | vide |
| `Replacement.Text` | `ReplaceWith` | vide |
| `MatchCase`, `MatchWholeWord`, `MatchWildcards`, `MatchSoundsLike`, `MatchAllWordForms`, `Format` | du même nom | `False` |
| `Forward` | `Forward` | `True` |
| `Wrap` | `Wrap` | `0` |

`Replace` n'a pas de propriété.

- `Execute` écrit dans ces propriétés les arguments reçus, dans l'ordre, jusqu'à celui qui provoque une erreur. `ClearFormatting`, de `Find` comme de `Replacement`, n'en change aucune.
- Une valeur est [convertie](#valeurs-inattendues) : `Text = 12` se relit `"12"`, et `MatchCase = 1` se relit `True`.
- `Text` accepte 256 caractères. `Replacement.Text` les refuse aussitôt, avec l'[erreur](#erreurs) d'une valeur trop longue, et devient vide.

## Enregistrement

`FileName` et `OutputFileName` ne sont pas envoyés au proxy, qui les refuse : ils peuvent contenir un nom de patient. L'adaptateur COM écrit le fichier sous le nom donné. Comme Word :

- il ajoute `.docx` ou `.pdf`, selon le format, à un nom qui ne contient aucun point : `nom` devient `nom.pdf`, mais `nom.prenom` et `nom.docx` restent tels quels, même pour un PDF, et `nom.` devient `nom` ;
- il fait partir un nom relatif du dossier « Documents », comme [à l'ouverture](#ouverture) ;
- sans nom, `SaveAs2` enregistre un DOCX dans le fichier ouvert, sauf en lecture seule ou pour un [`.doc`](#doc-ouvert) ;
- après un DOCX, c'est ce nouveau fichier qui est ouvert, et non plus le modèle : il n'est plus en lecture seule, et rouvrir le modèle donne un autre document. Après un PDF, rien ne change, sauf pour un [nouveau document](#nouveau-document).

Un nom peut avoir des barres obliques, comme `C:/sorties/a.pdf`. L'adaptateur COM l'accepte toujours. Word a refusé un tel nom pour un PDF dans sept relevés sur neuf, avec l'erreur d'un fichier impossible à écrire. Il l'a accepté dans les deux autres, et dans des essais plus courts. La cause n'est pas connue.

Word accepte les formats -1 à 26 dans `SaveAs2`, 17 (PDF) et 18 (XPS) dans `ExportAsFixedFormat`. Sans `FileFormat`, ou avec `16`, son format par défaut, il enregistre le même DOCX qu'avec `12`, sauf un [DOTX](#nouveau-document) ou un [`.doc`](#doc-ouvert) ouvert, sans `FileFormat`. Le proxy refuse les formats qu'il ne produit pas.

**Un fichier enregistré sous un nom en `.doc` contient lui aussi un DOCX**, comme avec Word, que le document vienne d'un DOCX ouvert ou d'un modèle. Word l'ouvre sans message : essayé avec neuf documents de chaque moteur et un des siens. Un Word d'avant 2007, ou un logiciel qui attend l'ancien format, ne le lira pas. Le [journal](../README.md#lire-le-journal) de l'adaptateur COM signale donc chacun de ces enregistrements. L'ancien format, que Word écrit avec `FileFormat=0`, est refusé : aucun des deux moteurs ne l'écrit.

Les 15 autres arguments de `SaveAs2` et les 12 suivants d'`ExportAsFixedFormat` sont acceptés s'ils sont omis ou à leur valeur par défaut, car Word rend alors le même document. `AddToRecentFiles`, `CompatibilityMode` et `IncludeDocProps` acceptent aussi [d'autres valeurs](#save-et-arguments-courants).

Comme Word, `SaveAs2` copie dans un PDF le titre, l'auteur, le sujet et les mots-clés du document ; `ExportAsFixedFormat` ne le fait qu'avec `IncludeDocProps=True`.

### PDF

Les moteurs dessinent le document tel qu'il est enregistré. Word en recalcule une partie. Le proxy refuse donc le PDF des documents suivants, dont il rend tout de même le DOCX :

| Contenu du document | PDF de Word |
|---|---|
| Modification suivie | document final avec `ExportAsFixedFormat`, marques de révision avec `SaveAs2` |
| Commentaire | bulles avec `SaveAs2` seulement ; refusé avec les deux méthodes |
| Texte masqué, même si seul un style inutilisé le demande | texte absent ; les moteurs le dessinent |
| Champ que Word recalcule à l'ouverture ou pour un PDF, comme `DATE`, `TIME`, `REF`, `PAGEREF`, `SEQ`, `STYLEREF` ou `PRINTDATE` | valeur du moment |
| [Symbole](#symboles) que le moteur ne sait pas dessiner comme Word | le symbole ; les moteurs dessinent un autre signe ou rien |
| Symbole mis en majuscules ou en petites majuscules, comme ✓ en Wingdings dans un titre | le symbole (petites majuscules non essayées) ; les moteurs dessinent un autre signe ou rien |
| Symbole de code 160, comme le plus petit carré de Wingdings, sauf dans une puce, et ↑ en Symbol (code 173), même si la police est ajoutée | le symbole ; les moteurs ne dessinent rien |
| Caractère U+00AD, U+2028 ou U+2029, même dans une valeur | trait d'union ou blanc ; les moteurs ne dessinent rien |
| Graphique | nombres et dates selon les réglages de Windows, comme « 3,5 » et « 01/05/2002 » ; les moteurs écrivent « 3.5 » et « 5/1/2002 » |

Les champs acceptés dans le corps, les notes et les zones de texte sont ceux dont Word met le résultat enregistré dans son PDF :

- calcul `=`, `HYPERLINK`, `IF`, `QUOTE`, `FILLIN`, `LINK`, `INCLUDEPICTURE`, `INCLUDETEXT`, `DATABASE`, `COMPARE` ;
- `AUTHOR`, `COMMENTS`, `CREATEDATE`, `DOCPROPERTY`, `EDITTIME`, `FILENAME`, `FILESIZE`, `INFO`, `KEYWORDS`, `LASTSAVEDBY`, `NUMCHARS`, `NUMWORDS`, `REVNUM`, `SUBJECT`, `TEMPLATE`, `TITLE`, `USERADDRESS`, `USERINITIALS`, `USERNAME` ;
- `ADDRESSBLOCK`, `GREETINGLINE`, `MERGEFIELD`, `MERGEREC`, `MERGESEQ`, `NEXT` ;
- `BIBLIOGRAPHY`, `CITATION`, `INDEX`, `TOA`, `TOC` ;
- `FORMCHECKBOX`, `FORMTEXT`.

Dans un en-tête ou un pied de page, où Word recalcule presque tout, seuls sont acceptés `HYPERLINK`, `PAGE` et `NUMPAGES`, sans option ou avec `\* MERGEFORMAT`, `\* Arabic` ou `\* ROMAN`. Dans le corps, `PAGE` et `NUMPAGES` sont refusés.

Le texte du PDF est celui de Word, à une exception près : les **majuscules accentuées**. Quand la mise en forme met un texte français en majuscules, Word enlève les accents, mais pas la cédille : « Rôle » devient « ROLE ». Les moteurs les gardent. Cela dépend d'une option de Word, `Options.AllowAccentedUppercase`, désactivée pendant les essais.

Sa présentation, elle, peut changer :

- Une police absente et sans [équivalent de mêmes largeurs](findings.md#licences) est remplacée par une autre : les lignes ne finissent pas au même endroit. Le journal la nomme.
- La coupure automatique des mots n'est pas faite : les lignes ne finissent pas au même endroit.
- Un emoji est dessiné en noir et blanc.
- Entre deux colonnes de largeurs différentes, suivies d'un autre texte sur la même page, les lignes ne sont pas réparties de même : Word en a mis 11 sur 12 dans la plus large, les moteurs 6 ou 8.
- La mise en forme que les moteurs [perdent](#mise-en-forme-perdue-par-les-moteurs) manque aussi dans le PDF.
- Un dessin VML à habillage « rapproché » ou « au travers » cache le début des lignes si le modèle ne donne pas son contour (`wrapcoords`). Word, lui, écarte le texte même sans ce contour, qu'il a écrit dans tous les documents relevés.
- Word ne tire des titres un plan de navigation qu'avec `SaveAs2`, `SaveAs` ou `CreateBookmarks=1`. Le proxy refuse cette valeur. ONLYOFFICE le fait toujours, Euro-Office jamais.
- Euro-Office n'y met pas les balises d'accessibilité, que Word et ONLYOFFICE écrivent toujours. Il peut aussi écrire une zone de texte plus tôt que Word : à l'écran rien ne change, mais un copier-coller donne un autre ordre.

### Symboles

Le moteur dessine les symboles suivants avec des polices du projet Wine. Ce sont les mêmes que dans Word, avec la même largeur. Mais ceux de Webdings, et ⇔ ⇐ ⇒ en Symbol, sont plus hauts d'un cinquième de la taille du texte, et les horloges de Wingdings ont moins de graduations ([détail](findings.md#polices-de-symboles)).

| Police | Codes | Dont |
|---|---|---|
| Symbol | 33 à 126 sauf 110, 161 à 229 sauf 162 et 173, 241, 242 | lettres grecques, • (183), ← → ↓ (172, 174, 175), ≤ ≥ ≠ (163, 179, 185) |
| Wingdings | 108, 110 à 119, 158 à 165 (160 dans une puce seulement), 167, 168, 183 à 194, 215 à 218, 223 à 226, 231 à 234, 252, 254 | ☐ (168), ☑ (254), ✓ (252), ● (108), ■ (110), □ (111), ❑ (113), ❖ (118), ○ (161), ▪ (167), ➢ (216), ← → ↑ ↓ (223 à 226) |
| Webdings | 48 à 54 | ◀ ▶ ▲ ▼ (51 à 54) |

Les autres symboles de ces polices, comme ☒ en Wingdings (253), et tous ceux de Wingdings 2, Wingdings 3, Marlett et MT Extra, font refuser le PDF tant que [leur police n'est pas ajoutée](../README.md#ajouter-des-polices). Une fois ajoutée, elle remplace celle de Wine. Il en va de même pour un caractère privé d'Unicode (U+E000 à U+F0FF) dans une police de texte, même livrée avec le moteur.

Ces contrôles ne voient pas tout : des lettres accentuées qui n'ont pas la même police que les autres (`w:hAnsi` différent de `w:ascii`) leur échappent. Dans un SmartArt ou une formule, le journal ne nomme pas une police absente qui vient d'un style ou du thème.

### Impression

`PrintOut` imprime sur l'imprimante par défaut de Windows, ou sur celle que l'application cliente a choisie, avec les réglages que l'utilisateur lui a donnés : recto verso, couleur, bac. Les pages sont celles du [PDF](#pdf) : un document dont le PDF est refusé ne s'imprime pas non plus. Ne s'imprime pas, de même, un document dont une police n'a pas pu être [corrigée pour Windows](findings.md#limites-constatées), qui mettrait Arial à la place.

Comme avec Word :

- `Application.ActivePrinter` (66) donne le nom de l'imprimante, sans son port. On y écrit ce nom, sans tenir compte des majuscules, ou `nom on port`, comme `nom on Ne01:`, avec `on` en minuscules et une seule espace de chaque côté. Le port n'est pas vérifié. Un texte vide revient à l'imprimante par défaut. Tout autre texte donne l'erreur `0x800A1460` et garde le dernier choix ;
- `Application.PrintOut` imprime le document actif, avec les règles de `Document.PrintOut` ;
- `Options.PrintBackground` (37) vaut `True` au départ, et garde la valeur écrite. `Application.BackgroundPrintingStatus` (86) se lit, même sans document, et ne s'écrit pas ;
- les 18 arguments de `Document.PrintOut` peuvent être omis, ou donnés à leur [valeur par défaut](api.md#donner-les-pages-à-imprimer) ;
- les pages se choisissent de `From` à `To` (`Range=3`), dans une liste comme `Pages="2,4-5"` (`Range=4`), ou une sur deux (`PageType`). L'ordre et les répétitions sont gardés, comme dans `4,2`, `5-4` et `2,2`, et les pages après la fin ignorées. Un choix vide ou sans aucun chiffre donne l'erreur `0x800A1415` ;
- `Copies` va de 1 à 32767, en nombre entier ou en chiffres dans un texte. Un autre nombre entier donne l'erreur `0x800A141C`, et un mot `0x800A141A`. Le reste est refusé, comme `2.6`, dont Word fait 2 ;
- `Collate` omis garde la dernière valeur donnée, `True` au départ. Avec `True`, les exemplaires sortent l'un après l'autre ; avec `False`, chaque page sort autant de fois ;
- chaque page sort sur une feuille de son format, à 2 mm près, et dans son sens. Un document peut en mêler plusieurs, comme A4, A5 et paysage. Si l'imprimante n'a pas ce format, une page plus petite que la feuille par défaut y garde sa taille. Elle est en haut et centrée en largeur, ou, en paysage, centrée en hauteur et contre le bord qui entre le premier dans l'imprimante. Le travail a les réglages de sa première feuille ;
- une page au format américain Lettre est réduite et centrée si la feuille par défaut de l'imprimante est au format A4. De même pour une page A4 sur une feuille Lettre ;
- ni le document ni `Saved` ne changent ;
- un document ouvert avec `Visible=False` est refusé, avec `0x800A11FD`, tant que l'application cliente ne l'a pas activé (`Document.Activate`). Un document créé ainsi (`Documents.Add`) est aussi refusé, alors que Word l'imprime (voir le tableau plus bas) ;
- **la file d'attente de l'imprimante montre le nom du document**, ou « Document1 » s'il n'a pas encore de fichier. D'autres postes peuvent le lire si l'imprimante est partagée. Word écrit « Microsoft Word - » devant ce nom, pas l'adaptateur COM. Un document qui a [perdu son nom](#nouveau-document) après un PDF s'appelle « Document » dans cette file.

`tests/printing_answers.jsonl` garde les réponses de Word aux questions de `tests/printing_answers.py`, avec les travaux qu'il a mis dans la file.

Le reste est voulu :

| Situation | Word | Adaptateur COM |
|---|---|---|
| Imprimante au départ | au démarrage, celle par défaut de Windows ; il garde ensuite la sienne, même si celle de Windows change | celle par défaut de Windows à chaque session |
| Imprimante choisie par `ActivePrinter` | en l'écrivant, il change aussi l'imprimante par défaut de Windows (mesuré, et [d'après Microsoft](https://learn.microsoft.com/en-us/office/vba/api/word.application.activeprinter)) | ne sert qu'à cette session ; l'imprimante par défaut de Windows ne bouge pas (vérifié sur les machines de GitHub) |
| Moment où `PrintOut` rend la main | aussitôt, sauf avec `Background=False`. Quitter Word à ce moment-là perd l'impression, sans erreur | quand Windows a reçu toutes les pages, quels que soient `Background` et `Options.PrintBackground` : rien n'est perdu, et un échec se voit. `BackgroundPrintingStatus` vaut donc toujours `0` |
| `Application.PrintOut` avec le nom d'un fichier (`FileName`) | non comparé | refusé |
| Plusieurs exemplaires | avec `Collate=True`, répète lui-même les pages. Sinon, laisse faire l'imprimante, qui peut [perdre cette demande](adr/0008-pages-dessinees-par-windows.md#conséquences) sans erreur | envoie toujours les pages de chaque exemplaire, dans l'ordre demandé : deux exemplaires prennent deux fois plus de temps. Une imprimante qui agrafe devrait les prendre pour un seul document |
| Recto verso | non comparé | un seul exemplaire part tel quel. S'il y en a plusieurs, chacun commence sur une nouvelle feuille, comme une page d'un autre papier que la précédente : un dos peut donc rester blanc. Avec `Collate=False`, c'est chaque feuille qui sort autant de fois. Essayé seulement avec une fausse imprimante du réseau |
| `Copies=""` | imprime sans fin avec `Collate=True` | refusé |
| Choix de pages toutes après la fin | n'imprime rien, sans erreur | erreur `0x800A1415` |
| Choix de pages dans un document qui ne les numérote pas de 1 à n, en chiffres | suit le numéro que porte chaque page. Avec trois sections numérotées 1 et 2, `Pages="2"` imprime cinq pages sur six | refusé. Le document s'imprime toujours en entier |
| Choix de pages dans un document dont une police manque au service | suit ses propres pages | suit celles du PDF. Il peut en avoir [plus ou moins](findings.md#une-application-écrite-pour-word), et le même numéro ne désigne plus le même texte. Le journal du proxy nomme les polices qui manquent |
| Sélection (`Range=1`), page courante (`Range=2`), page d'une section (`p2s1`) | les imprime | refusé |
| Pages écrites autrement que `2,4-5` : espace, zéro en tête, tiret espacé (`02`, ` 2`, `2 - 3`, `0-2`) | les accepte | refusé |
| Suite à l'envers qui commence après la fin, comme `9-4` dans cinq pages | imprime les pages 5 et 4 | refusé |
| `Pages="-"` | imprime toutes les pages | erreur `0x800A1415`, comme pour un choix sans chiffre |
| Imprimante qui demande un nom de fichier ou un numéro à l'écran, comme « Microsoft Print to PDF » | non comparé | refusé, sans fenêtre |
| Page d'un format que l'imprimante n'a pas, et plus grande que sa feuille par défaut | la coupe, sans erreur. Une page de 330 × 500 mm est même sortie blanche, sur une feuille Lettre au lieu de l'A4 | refusé, et aucune page n'est imprimée |
| Page d'un format que l'imprimante n'a pas, mais qui tient sur une autre de ses feuilles | prend parfois cette feuille : une bande de 200 × 100 mm est sortie sur une enveloppe DL (220 × 110 mm), et non sur l'A4 par défaut. Avec Lettre par défaut, une page de 205 × 290 mm est sortie sur la feuille américaine Legal | garde la feuille par défaut, et refuse la page si elle n'y tient pas |
| Aucune imprimante par défaut, ou imprimante choisie que Windows n'a plus | non comparé | erreur `0x800A1460`, celle de Word pour une imprimante inconnue |
| Imprimante qui ne répond plus | non comparé | erreur `0x80004005` après une minute sans progrès. Le travail est annulé, mais des pages ont pu sortir |
| Travail supprimé de la file pendant l'envoi | non comparé | erreur `0x80004005` |
| Document créé invisible (`Documents.Add`, `Visible=False`) puis imprimé | l'imprime | refusé avec `0x800A11FD`, tant que l'application cliente ne l'a pas activé |
| DOCX enregistré ensuite | garde la date de la dernière impression | ne la garde pas |

Windows peut aussi gérer lui-même l'imprimante par défaut : il prend alors [la dernière employée](https://support.microsoft.com/en-us/windows/set-a-default-printer-in-windows-e10cf8b8-e596-b102-bf84-c41022b5036f), quel que soit le logiciel. Dans ce cas, imprimer sur une autre imprimante peut la changer.

« Imprimé » veut dire que Windows a reçu toutes les pages, et non que le papier est sorti.

## Modèles refusés à l'ouverture

Sauf pour les trois premiers, les moteurs en perdent ou changent le contenu, ou n'y remplacent pas le texte et n'y mettent pas les champs à jour comme Word. Le message nomme ce qui est en cause. Word, lui, les ouvre tous, sauf un modèle à mot de passe : il le demande à l'écran. Certains ne lui ont pas été soumis :

- le `.doc` qui contient des macros, un sous-document, un déplacement suivi, un balisage XML personnalisé ou des millions de caractères, et celui d'avant Word 97 ;
- le document importé, le sous-document et le contrôle de texte enrichi lié à des données ;
- l'excès d'éléments XML imbriqués, et le préfixe inhabituel dans un SmartArt ;
- le graphique d'un genre récent, en secteurs de secteur, en aires ou en surface 3D, ou aux étiquettes prises dans des cellules ;
- l'image WebP, le BMP peu courant, et l'image dont le lien n'a pas les mêmes majuscules que son fichier.

La liste des modèles refusés :

- **Macros** : DOCM et DOTM, qui peuvent en contenir. Rien n'y a été comparé à Word.
- **RTF, HTML ou XML nommé `.doc`** : Word l'ouvre. Rien n'y a été comparé non plus.
- **DOTX sans l'extension `.dotx`**, comme `modele.tmp`, avec `Documents.Open` : Word l'enregistre en DOTX si l'application cliente ne donne pas de format. `Documents.Add` l'accepte.
- **`.doc`** : le service le [convertit en DOCX](adr/0007-modeles-doc-lus-par-le-moteur.md), auquel s'applique tout le reste de cette liste. Il le refuse si la conversion perd du texte, un trait d'union insécable, une cellule de tableau, une image ou un autre dessin. Il refuse aussi un champ verrouillé, un champ `DOCPROPERTY`, dont la conversion peut perdre la propriété, et des mises en forme ajoutées par un enregistrement rapide, qu'elle perd. Il refuse enfin des macros, un mot de passe, un tableau dans un tableau, un modèle `.dot`, un format d'avant Word 97 et un texte de plus de trois millions de caractères environ, trop long pour être converti.
- **DOTX donné à [`Documents.Add`](#nouveau-document)** : tout champ que Word met alors à jour, comme `AUTHOR`, `CREATEDATE`, `IF`, `MERGEFIELD` ou `REF`. Sont acceptés ceux dont Word garde le résultat, comme `HYPERLINK`, `PAGE`, `TOC`, un calcul ou un champ de formulaire ([liste](../engine-adapter/fields.py)). `NUMPAGES` ne l'est que dans un en-tête ou un pied de page. `DATE` et `TIME` suivent la même règle que dans un DOCX.
- **Suivi des modifications** : suivi activé, déplacement, cellule de tableau insérée ou supprimée, contrôle de contenu inséré ou supprimé.
- **Contrôles de contenu** : groupe verrouillé, contrôle autour d'une ligne ou d'une cellule de tableau, contrôle lié à une propriété du document ou à des données XML. Word remplace aussi le repère dans la propriété ou dans les données ; les moteurs l'y laissent, et Word l'afficherait de nouveau à l'ouverture du document enregistré.
- **Champs** : `SAVEDATE`, champ marqué comme périmé (`w:dirty`), réglage qui met à jour tous les champs (`w:updateFields`). Word les recalcule à l'ouverture, les moteurs gardent l'ancien résultat. `DOCVARIABLE` est refusé aussi : les moteurs perdent les variables du document, et Word y mettrait une erreur à la prochaine mise à jour des champs.
- **Date du jour** (`DATE`, `TIME`) : seulement si elle est verrouillée (`w:fldLock`), ou placée dans le code d'un autre champ. Dans le corps, aussi si son résultat enregistré est vide, ou si ce résultat ou son format contient [un signe étranger aux dates](#selon-le-texte-cherché).
- **XML** : préfixe inhabituel pour un espace de noms de Word (`w`, `r`, `m`, `a`, `wp`, `dgm`, `mc` ou `v`) ; texte en plusieurs versions (`mc:AlternateContent`), ou dans un balisage étranger à Word (`mc:ProcessContent`) ; plus de 256 éléments imbriqués. Les moteurs perdent ce contenu. Word écrit lui-même en deux versions un emoji choisi dans le panneau de Windows.
- **Texte** : guide phonétique, sens d'écriture imposé, trait d'union conditionnel, tabulation d'alignement, numéro de page ou date d'un ancien format.
- **Graphiques** ([détail](findings.md#limites-constatées)) : en bulles, en secteurs de secteur, en aires ou en surface 3D, que les moteurs changent en un autre genre ; aux étiquettes prises dans des cellules, qu'Euro-Office perd ; sans classeur, car Word pourrait ne plus ouvrir le document enregistré ; d'un genre récent, comme la cascade, l'entonnoir ou l'histogramme, jamais comparé à Word.
- **Symboles** : dans un graphique, un SmartArt ou une formule, un symbole dont les moteurs effacent la police ou le signe ([détail](findings.md#limites-constatées)).
- **Images** ([détail](findings.md#limites-constatées)) : tout format que l'un des moteurs peut perdre, ou dessiner en noir. Ils gardent PNG, JPEG, GIF, SVG, WMF, EMF et le BMP ordinaire : sans compression ni transparence, avec un en-tête de 40 octets. TIFF, WebP, AVIF et EMZ sont donc refusés. Sont refusées aussi une image seulement liée à un fichier, sans copie dans le document, et une image introuvable sous le nom exact que donne son lien, majuscules comprises. Une fois convertie en PNG et copiée dans le document, l'image est acceptée.
- **Autres** : balisage XML personnalisé, ligne de tableau masquée, document importé, sous-document, protection contre les modifications. Une protection inactive est acceptée, sauf celle qui impose le suivi des modifications : les moteurs activent alors ce suivi.

La liste vient d'essais. Sauf pour les images, un contenu qui n'y figure pas et que le moteur perdrait n'est donc pas détecté.

Les autres modèles qui affichent la date du jour sont acceptés, mais ne s'enregistrent [qu'en DOCX](#pdf). Word y met la date du jour à chaque ouverture, comme dans le modèle. Un logiciel qui ne met pas les champs à jour, comme les deux moteurs, montre la date enregistrée dans le modèle.

## Mise en forme perdue par les moteurs

Relevé en ouvrant puis en enregistrant une propriété à la fois, avec chacune de ses valeurs. Le proxy accepte ces modèles, car leur texte est intact.

- **Traits** : une bordure pointillée, double ou ondulée devient une ligne simple, de même épaisseur et de même couleur, sans ombre. Un soulignement devient simple aussi, et perd sa couleur. La « ligne horizontale » de Word (`o:hr`) devient un cadre fin avec ONLYOFFICE, et [disparaît avec Euro-Office](findings.md#un-logiciel-de-cabinet-médical).
- **Caractères** : bordure, contour, ombre, relief, gravure, animation, halo, reflet, effet 3D, point d'accentuation, largeur imposée ou étirée, crénage, variantes des lettres et des chiffres.
- **Paragraphes** : coupure de mots interdite, retraits en miroir, justification répartie ou arabe, alignement vertical dans la ligne, sens du texte, barre verticale, réglages propres aux langues d'Asie.
- **Listes** : une puce en image devient la puce ordinaire du même niveau.
- **Cellules** : diagonales, texte ajusté à la largeur ou réparti sur la hauteur.
- **Tableaux** : bordures intérieures d'une mise en forme conditionnelle, hauteur réduite d'une ligne vide, distinction entre plusieurs lignes de titre, colonnes de droite à gauche.
- **Champs** : verrou (`w:fldLock`), qui empêche Word de les mettre à jour.
- **Pages** : alignement vertical, bac de l'imprimante, sens d'écriture vertical ou de droite à gauche, report des notes de fin à la section suivante.
- **Document** : variables, affichage du fond de page, polices incorporées, lien entre deux zones de texte.
- **Réglages** : impression en livret ou à deux pages par feuille, réglages fins de la ponctuation et des bordures de page, plupart des réglages de compatibilité avec d'anciennes versions de Word.
- **Images** : un BMP devient un JPEG, un peu moins net, et la copie en PNG d'une image SVG est refaite. Euro-Office change aussi EMF et WMF en SVG, avec une copie en PNG. PNG, JPEG et GIF restent identiques. D'une image liée à un fichier, seule la copie est gardée, sans le lien.
- **Écrits autrement** : un caractère spécial devient une lettre dans sa police, et un dessin VML, comme un filigrane, une forme plus récente.
- **Modèles `.doc`** : la ligne vide de la fin, et les propriétés ajoutées au document. Une adresse placée à côté d'un logo reste d'un seul bloc, alors que Word en colle les premières lignes au logo : les moteurs perdent un réglage de compatibilité, `doNotSuppressIndentation`. À cela près, neuf modèles d'une application réelle, une fois remplis, ont avec chaque moteur le texte, les tableaux, les images et le nombre de pages de ceux de Word.

## Piège de pywin32

En liaison tardive, pywin32 ignore sans erreur tout argument placé après un argument omis. `Find.Execute(FindText=…, ReplaceWith=…, Replace=2)` renvoie `True` et ne remplace rien ; `Documents.Open(FileName=…, ReadOnly=True)` ouvre en écriture. Constaté avec les versions 308, 310, 311 et 312 ; un correctif attend depuis 2023 ([pywin32#2150](https://github.com/mhammond/pywin32/pull/2150)). PowerShell n'a pas ce défaut.

L'application cliente de test passe donc tous ses arguments par position, sans en sauter. Une application réelle écrite avec pywin32 peut avoir ce défaut avec Word aussi : le vérifier avant d'accuser l'adaptateur COM.
