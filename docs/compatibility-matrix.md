# Matrice de compatibilité

Ce que l'application cliente demande à Word, ce que Word répond et ce que fait le proxy. Relevé les 22 et 23 décembre 2026 avec Word 16.0.20625 et pywin32 312. Cette liste est le cahier des charges de l'adaptateur COM. Il fait déjà **tous les appels de l'application cliente**, mais ne suit pas encore Word pour les arguments omis, les noms de fichiers incomplets, les fichiers déjà ouverts et les erreurs sur les fichiers. De `Documents.Open`, il ne lit que `FileName` : il ignore les autres arguments au lieu de refuser ceux qui n'ont jamais été comparés à Word.

« Refusé » veut dire que le proxy rend l'erreur `0x80004001` sans toucher au document. C'est le sort de toute demande dont le résultat n'est pas garanti identique à celui de Word, à trois exceptions près : les apostrophes et guillemets droits d'une valeur [restent droits](#selon-la-valeur), [une partie de la mise en forme](#mise-en-forme-perdue-par-les-moteurs) se perd, et le [PDF](#pdf) est jugé sur son texte, pas sur sa mise en page.

## Appels de l'application cliente

72 appels pour trois patients, soit 23 par patient, plus 3 pour l'application.

| Appel | DISPID | Nature | Arguments transmis | Retour | Proxy |
|---|---|---|---|---|---|
| `Application.Visible` | 23 | écriture | `False` | | |
| `Application.DisplayAlerts` | 94 | écriture | `0` | | |
| `Application.Documents` | 6 | lecture | | `Documents` | |
| `Documents.Open` | 19 | méthode | `FileName`, `ConfirmConversions=False`, `ReadOnly=True` (3 sur 16) | `Document` | ouvre le contenu du fichier |
| `Document.Content` | 41 | lecture | | `Range` | |
| `Range.Find` | 262 | lecture | | `Find` | |
| `Find.ClearFormatting` | 31 | méthode | | | |
| `Find.Replacement` | 25 | lecture | | `Replacement` | |
| `Replacement.ClearFormatting` | 20 | méthode | | | |
| `Find.Execute` | 444 | méthode | de `FindText` à `Replace` (11 sur 15) | booléen | remplace, avec ces 11 arguments seulement ; certains [peuvent manquer](#arguments-omis) |
| `Document.SaveAs2` | 568 | méthode | `FileName`, `FileFormat=12` (2 sur 17) | | rend un DOCX (`FileFormat=12`) ou un PDF (`17`), voir plus bas |
| `Document.ExportAsFixedFormat` | 552 | méthode | `OutputFileName`, `ExportFormat=17`, puis 12 valeurs par défaut (14 sur 15) | | rend un PDF, avec ces 12 valeurs ou sans elles |
| `Document.Close` | 1105 | méthode | `SaveChanges=0` (1 sur 3) | | ferme, `SaveChanges=0` seulement |
| `Application.Quit` | 1105 | méthode | `SaveChanges=0` (1 sur 3) | | ferme la session, `SaveChanges=0` seulement |

Dernière colonne vide : l'appel ne change pas le document et ne concerne pas le proxy. L'adaptateur COM y répondra seul.

Dans un Word démarré par COM, `Visible` vaut déjà `False` et `DisplayAlerts` déjà `0`. Word convertit ce qu'on y écrit : `Visible = -1` se relit `True`, et `DisplayAlerts = True` ou `"-1"` se relit `-1`. `DisplayAlerts` n'accepte que `0`, `-1` et `-2`.

L'application ne donne que deux arguments à `ExportAsFixedFormat` : pywin32 ajoute les valeurs par défaut lues dans la bibliothèque de types.

pywin32 trouve ces numéros dans la bibliothèque de types de Word, sans jamais appeler `GetIDsOfNames`. L'adaptateur COM décrit donc ses types lui aussi : sans cela, pywin32 lirait une méthode avant de l'appeler, recevrait l'erreur `0x800A16E6` et s'arrêterait là.

Les interfaces de l'adaptateur COM ont d'[autres identifiants](adr/0004-nom-propre-a-l-adaptateur-com.md) que celles de Word :

| Interface de Word | IID |
|---|---|
| `_Application` | `{00020970-0000-0000-C000-000000000046}` |
| `Documents` | `{0002096C-0000-0000-C000-000000000046}` |
| `_Document` | `{0002096B-0000-0000-C000-000000000046}` |
| `Range` | `{0002095E-0000-0000-C000-000000000046}` |
| `Find` | `{000209B0-0000-0000-C000-000000000046}` |
| `Replacement` | `{000209B1-0000-0000-C000-000000000046}` |
| Bibliothèque de types, version 8.7 | `{00020905-0000-0000-C000-000000000046}` |

### Arguments de chaque méthode

Dans l'ordre de Word, qui sert aux appels par position :

- `Documents.Open` : `FileName`, `ConfirmConversions`, `ReadOnly`, `AddToRecentFiles`, `PasswordDocument`, `PasswordTemplate`, `Revert`, `WritePasswordDocument`, `WritePasswordTemplate`, `Format`, `Encoding`, `Visible`, `OpenAndRepair`, `DocumentDirection`, `NoEncodingDialog`, `XMLTransform`.
- `Find.Execute` : `FindText`, `MatchCase`, `MatchWholeWord`, `MatchWildcards`, `MatchSoundsLike`, `MatchAllWordForms`, `Forward`, `Wrap`, `Format`, `ReplaceWith`, `Replace`, `MatchKashida`, `MatchDiacritics`, `MatchAlefHamza`, `MatchControl`.
- `Document.SaveAs2` : `FileName`, `FileFormat`, `LockComments`, `Password`, `AddToRecentFiles`, `WritePassword`, `ReadOnlyRecommended`, `EmbedTrueTypeFonts`, `SaveNativePictureFormat`, `SaveFormsData`, `SaveAsAOCELetter`, `Encoding`, `InsertLineBreaks`, `AllowSubstitutions`, `LineEnding`, `AddBiDiMarks`, `CompatibilityMode`.
- `Document.ExportAsFixedFormat` : `OutputFileName`, `ExportFormat`, `OpenAfterExport`, `OptimizeFor`, `Range`, `From`, `To`, `Item`, `IncludeDocProps`, `KeepIRM`, `CreateBookmarks`, `DocStructureTags`, `BitmapMissingFonts`, `UseISO19005_1`, `FixedFormatExtClassPtr`.
- `Document.Close` et `Application.Quit` : `SaveChanges`, `OriginalFormat`, `RouteDocument`.

### Demande de `Word.Application`

| Demande | Word obtenu |
|---|---|
| `Dispatch` de pywin32 | celui qui est déjà ouvert, même démarré par un autre programme ; sinon un nouveau |
| `DispatchEx` de pywin32, `CreateObject` de VBScript, `New-Object` de PowerShell | un nouveau à chaque fois |

L'adaptateur COM en donnera toujours un nouveau : deux demandes ne partageront jamais une session.

### Ouverture

Chaque argument de `Documents.Open` a été essayé seul, avec `FileName`. Le DOCX rempli puis enregistré est le même, à deux détails près :

- sans `ReadOnly=True`, `DocSecurity` vaut 0 au lieu de 4 dans les propriétés du fichier ;
- `Visible=False` change le mode d'affichage (`w:view`).

Valeurs essayées :

- `False` pour `ConfirmConversions` et `OpenAndRepair` ;
- `True` et `False` pour `ReadOnly`, `AddToRecentFiles`, `Revert`, `Visible` et `NoEncodingDialog` ;
- `0` pour `Format`, `Encoding` et `DocumentDirection` ;
- texte vide pour `PasswordDocument`, `PasswordTemplate`, `WritePasswordDocument`, `WritePasswordTemplate` et `XMLTransform`.

| `FileName` | Word |
|---|---|
| Avec des barres obliques, comme `C:/modeles/a.docx` | ouvert |
| Relatif, comme `a.docx`, `sous\a.docx` ou `.\sous\a.docx` | cherché dans le dossier « Documents » du compte Windows, et non dans celui de l'application cliente |
| Sans extension | modèle absent : Word n'ajoute pas `.docx` |
| D'un fichier déjà ouvert dans ce Word, quelle que soit la casse | rend le même document, avec ses remplacements ; il n'y en a toujours qu'un d'ouvert |
| Vide | n'ouvre rien, sans erreur |

### Objets gardés trop longtemps

| Objet | Après `Document.Close` | Après `Application.Quit` |
|---|---|---|
| `Application`, `Documents` | répond | `0x800706BA` |
| `Document` | `0x80010108` | `0x800706BA` |
| `Range`, `Find`, `Replacement` | `0x800A16C1` | `0x800706BA` |

Word peut encore répondre à un appel qui suit `Quit` de très près. pywin32 remplace `0x800706BA` par une `AttributeError` pour un membre dont il n'a pas encore demandé le numéro.

### Fermeture sans `SaveChanges`

Avec `DisplayAlerts = 0` :

| Document | `Document.Close()` | `Application.Quit()` |
|---|---|---|
| Non modifié | fermé | Word quitte |
| Modifié, ouvert en lecture seule | une fenêtre « Save As » bloque l'application cliente ; la fermer donne `0x800A1423` | une fenêtre s'ouvre ; la fermer n'enregistre rien |
| Modifié, ouvert en écriture | **enregistré dans le modèle, sans question** | une fenêtre s'ouvre ; la fermer n'enregistre rien |

Le proxy n'accepte que `SaveChanges=0`.

## Erreurs

| Situation | HRESULT | Code de Word (`scode`) | Proxy |
|---|---|---|---|
| Modèle absent | `0x80020009` | `0x800A1436` | |
| Modèle verrouillé par un autre programme | `0x80020009` | `0x800A1551` | |
| `Documents.Open` d'un dossier | `0x80020009` | `0x800A154F` | |
| Modèle qui n'est pas un DOCX, ou dont le corps est tronqué ou contient une DTD | `0x80020009` | `0x800A1401` | même code |
| Classeur, archive tronquée, ou DOCX dont une partie est absente, illisible ou en double, ou dont les styles contiennent une DTD | `0x80020009` | `0x800A16A0` | `0x800A1401` |
| Contenu d'un modèle DOTX ou d'un document DOCM dans un fichier `.docx` | `0x80020009` | `0x800A141F` | `0x800A1401` |
| Remplacement dans un document protégé contre les modifications | `0x80020009` | `0x800A11FD` | modèle refusé dès l'ouverture |
| DOCX enregistré dans un dossier absent | `0x80020009` | `0x800A1420` | |
| DOCX enregistré sur un fichier verrouillé | `0x80020009` | `0x800A14E9` | |
| `SaveAs2` sans nom, ou sur le fichier ouvert, d'un document en lecture seule | `0x80020009` | `0x800A1423` | |
| PDF vers un dossier absent ou un fichier verrouillé, avec `SaveAs2` | `0x80020009` | `0x800A1066` | |
| PDF vers un dossier absent ou un fichier verrouillé, avec `ExportAsFixedFormat` | `0x80020009` | `0x80004005` | |
| Format inconnu de `SaveAs2` : 27 à 32767, sauf 28 et 101 | `0x80020009` | `0x800A1200` | même code |
| Format 28 ou 101 de `SaveAs2` | `0x80020009` | `0x800A1066` | refusé |
| Format de `SaveAs2` inférieur à -1 ou supérieur à 32767 | `0x80020009` | `0x800A239E` | refusé |
| Format de `ExportAsFixedFormat` autre que 17 et 18 | `0x80020009` | `0x80070057` | même code |
| Valeur de remplacement de 256 caractères | `0x80020009` | `0x800A16DE` | même code |
| `^` en fin de valeur ou suivi d'une espace | `0x80020009` | `0x800A15F8` | refusé |
| Document déjà fermé | `0x80010108` | | même code |
| `Range`, `Find` ou `Replacement` gardé après la fermeture de son document | `0x80020009` | `0x800A16C1` | |
| Word déjà quitté | `0x800706BA` | | même code |
| Membre ou argument inconnu | `0x80020006` | | |
| Numéro inconnu, ou écriture d'une propriété en lecture seule | `0x80020003` | | |
| Argument obligatoire absent | `0x8002000F` | | |
| Argument de trop | `0x8002000E` | | |
| Propriété impossible à convertir, comme `Find.MatchCase = "abc"` ou `Visible = None` | `0x80020005` | | |
| Nombre trop grand pour la propriété, comme `DisplayAlerts = 2**40` | `0x8002000A` | | |
| Argument impossible à convertir, comme `Find.Execute(MatchCase="abc")` | `0x80020009` | `0x80020005` | |
| Propriété hors limites, comme `DisplayAlerts = 5` | `0x80020009` | `0x800A16D3` | |
| Méthode lue comme une propriété | `0x80020009` | `0x800A16E6` | |
| Propriété appelée comme une méthode | `0x80020009` | `0x800A16E7` | |

Dernière colonne vide : l'adaptateur COM rendra l'erreur seul.

Quand une demande a deux erreurs, Word donne d'abord celle du document fermé, puis celle du format inconnu, puis celle du dossier absent. Une valeur trop longue est une erreur même si le repère est absent. Un nom de membre s'écrit sans respecter la casse. pywin32 fait de `0x80020006` une `AttributeError`.

Une erreur `0x80020009` porte aussi la source « Microsoft Word » et un message, comme `String parameter too long.` pour une valeur trop longue. Celle du format d'export inconnu n'a ni l'un ni l'autre. Ces messages viennent d'un Word en anglais : l'adaptateur COM peut donner ceux du proxy à la place.

Ne sont pas des erreurs : un fichier de sortie existant est écrasé, et un repère absent donne `False`. Un enregistrement en PDF par `SaveAs2` ne change pas le nom du document ouvert. Un modèle vide, de 0 octet, s'ouvre dans Word comme un document vide ; le proxy le refuse, avec `0x800A1401`.

Word refuse aussi quelques écritures rares d'une partie en double : `word/%64ocument.xml`, un point ou une espace à la fin du nom, ou un dossier du même nom. Le proxy ouvre alors le modèle, et rend le même texte que sans ce double.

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
| `Replace` | `1`, ou `0` si `ReplaceWith` est omis aussi | seule la première occurrence est remplacée, ou aucune | refusé |

**Un argument omis prend en fait la valeur de la propriété du même objet `Find`.** Le tableau donne donc les valeurs d'un objet neuf. `MatchCase=True` compte encore s'il a été réglé avant l'appel, ou donné à l'appel précédent. `Format` vaut `True` si l'application cliente a réglé une mise en forme à chercher. Un même `Range` rend toujours le même `Find`, mais `Document.Content` rend un nouveau `Range`, donc un `Find` neuf, à chaque lecture.

Le proxy traite chaque demande comme venant d'un objet neuf. L'adaptateur COM devra donc suivre ces propriétés et envoyer la valeur de celles qui ont changé :

| Propriété de `Find` | Argument | Valeur d'un objet neuf |
|---|---|---|
| `Text` | `FindText` | vide |
| `Replacement.Text` | `ReplaceWith` | vide |
| `MatchCase`, `MatchWholeWord`, `MatchWildcards`, `MatchSoundsLike`, `MatchAllWordForms`, `Format` | du même nom | `False` |
| `Forward` | `Forward` | `True` |
| `Wrap` | `Wrap` | `0` |

`Replace` n'a pas de propriété.

- `Execute` écrit dans ces propriétés les arguments reçus. `ClearFormatting`, de `Find` comme de `Replacement`, n'en change aucune.
- Une valeur est convertie : `Text = 12` se relit `"12"`, et `MatchCase = 1` se relit `True`.
- `Text` accepte 256 caractères. `Replacement.Text` les refuse aussitôt, avec l'[erreur](#erreurs) d'une valeur trop longue.

## Enregistrement

`FileName` et `OutputFileName` ne sont pas envoyés au proxy, qui les refuse : ils peuvent contenir un nom de patient. L'adaptateur COM écrit le fichier sous le nom donné. Comme Word, il ajoute `.docx` ou `.pdf`, selon le format, seulement si le nom n'a pas d'extension : `nom` devient `nom.pdf`, mais `nom.prenom` et `nom.docx` restent tels quels, même pour un PDF.

Un nom relatif part du dossier « Documents », comme [à l'ouverture](#ouverture). Après un DOCX, c'est ce nouveau fichier qui est ouvert, et non plus le modèle. Après un PDF, rien ne change.

Word accepte les formats -1 à 26 dans `SaveAs2`, 17 (PDF) et 18 (XPS) dans `ExportAsFixedFormat`. Le proxy refuse ceux qu'il ne produit pas.

Les 15 autres arguments de `SaveAs2` et les 12 suivants d'`ExportAsFixedFormat` sont acceptés s'ils sont omis ou à leur valeur par défaut, car Word rend alors le même document. `CompatibilityMode=65535`, au contraire, le change.

Comme Word, `SaveAs2` copie dans un PDF le titre, l'auteur, le sujet et les mots-clés du document ; `ExportAsFixedFormat` ne les y met pas.

### PDF

Les moteurs impriment le document tel qu'il est enregistré. Word en recalcule une partie. Le proxy refuse donc le PDF des documents suivants, dont il rend tout de même le DOCX :

| Contenu du document | PDF de Word |
|---|---|
| Modification suivie | document final avec `ExportAsFixedFormat`, marques de révision avec `SaveAs2` |
| Commentaire | bulles avec `SaveAs2` seulement ; refusé avec les deux méthodes |
| Texte masqué, même si seul un style inutilisé le demande | texte absent ; les moteurs l'impriment |
| Champ recalculé à l'ouverture ou à l'impression, comme `DATE`, `TIME`, `REF`, `PAGEREF`, `SEQ`, `STYLEREF` ou `PRINTDATE` | valeur du moment |
| [Symbole](#symboles) que le moteur ne sait pas dessiner comme Word | le symbole ; les moteurs impriment un autre signe ou rien |
| Symbole mis en majuscules ou en petites majuscules, comme ✓ en Wingdings dans un titre | non essayé ; les moteurs impriment un autre signe ou rien |
| Symbole de code 160, comme le plus petit carré de Wingdings, sauf dans une puce, et ↑ en Symbol (code 173), même si la police est ajoutée | le symbole ; les moteurs n'impriment rien |
| Caractère U+00AD, U+2028 ou U+2029, même dans une valeur | trait d'union ou blanc ; les moteurs n'impriment rien |

Les champs acceptés dans le corps, les notes et les zones de texte sont ceux dont Word imprime le résultat enregistré :

- calcul `=`, `HYPERLINK`, `IF`, `QUOTE`, `FILLIN`, `LINK`, `INCLUDEPICTURE`, `INCLUDETEXT`, `DATABASE`, `COMPARE` ;
- `AUTHOR`, `COMMENTS`, `CREATEDATE`, `DOCPROPERTY`, `EDITTIME`, `FILENAME`, `FILESIZE`, `INFO`, `KEYWORDS`, `LASTSAVEDBY`, `NUMCHARS`, `NUMWORDS`, `REVNUM`, `SUBJECT`, `TEMPLATE`, `TITLE`, `USERADDRESS`, `USERINITIALS`, `USERNAME` ;
- `ADDRESSBLOCK`, `GREETINGLINE`, `MERGEFIELD`, `MERGEREC`, `MERGESEQ`, `NEXT` ;
- `BIBLIOGRAPHY`, `CITATION`, `INDEX`, `TOA`, `TOC` ;
- `FORMCHECKBOX`, `FORMTEXT`.

Dans un en-tête ou un pied de page, où Word recalcule presque tout, seuls sont acceptés `HYPERLINK`, `PAGE` et `NUMPAGES`, sans option ou avec `\* MERGEFORMAT`, `\* Arabic` ou `\* ROMAN`. Dans le corps, `PAGE` et `NUMPAGES` sont refusés.

Le texte du PDF est celui de Word, mais pas toujours sa présentation :

- Une police absente et sans [équivalent de mêmes largeurs](findings.md#licences) est remplacée par une autre : les lignes ne finissent pas au même endroit. Le journal la nomme.
- La coupure automatique des mots n'est pas faite : les lignes ne finissent pas au même endroit.
- Un emoji est imprimé en noir et blanc.
- La mise en forme que les moteurs [perdent](#mise-en-forme-perdue-par-les-moteurs) manque aussi dans le PDF.
- Word ne tire des titres un plan de navigation qu'avec `SaveAs2`. ONLYOFFICE en met un dans tous les PDF, Euro-Office dans aucun.
- Euro-Office n'y met pas les balises d'accessibilité, que Word et ONLYOFFICE écrivent toujours.

### Symboles

Le moteur dessine les symboles suivants avec des polices du projet Wine. Ce sont les mêmes que dans Word, avec la même largeur. Mais ceux de Webdings, et ⇔ ⇐ ⇒ en Symbol, sont plus hauts d'un cinquième de la taille du texte, et les horloges de Wingdings ont moins de graduations ([détail](findings.md#polices-de-symboles)).

| Police | Codes | Dont |
|---|---|---|
| Symbol | 33 à 126 sauf 110, 161 à 229 sauf 162 et 173, 241, 242 | lettres grecques, • (183), ← → ↓ (172, 174, 175), ≤ ≥ ≠ (163, 179, 185) |
| Wingdings | 108, 110 à 119, 158 à 165 (160 dans une puce seulement), 167, 168, 183 à 194, 215 à 218, 223 à 226, 231 à 234, 252, 254 | ☐ (168), ☑ (254), ✓ (252), ● (108), ■ (110), □ (111), ❑ (113), ❖ (118), ○ (161), ▪ (167), ➢ (216), ← → ↑ ↓ (223 à 226) |
| Webdings | 48 à 54 | ◀ ▶ ▲ ▼ (51 à 54) |

Les autres symboles de ces polices, comme ☒ en Wingdings (253), et tous ceux de Wingdings 2, Wingdings 3, Marlett et MT Extra, font refuser le PDF tant que [leur police n'est pas ajoutée](../README.md#ajouter-des-polices). Une fois ajoutée, elle remplace celle de Wine. Il en va de même pour un caractère privé d'Unicode (U+E000 à U+F0FF) dans une police de texte, même livrée avec le moteur.

Ni un symbole mal dessiné ni une police absente ne sont détectés dans des lettres accentuées qui n'ont pas la même police que les autres (`w:hAnsi` différent de `w:ascii`).

## Modèles refusés à l'ouverture

Les moteurs perdent ou changent le contenu de ces modèles, ou n'y remplacent pas le texte et n'y mettent pas les champs à jour comme Word. Le message nomme le contenu en cause. Word, lui, les ouvre tous. Quatre ne lui ont pas été soumis : le document importé, le sous-document, le contrôle de texte enrichi lié à des données et l'excès d'éléments XML imbriqués.

- **Suivi des modifications** : suivi activé, déplacement, cellule de tableau insérée ou supprimée, contrôle de contenu inséré ou supprimé.
- **Contrôles de contenu** : groupe verrouillé, contrôle autour d'une ligne ou d'une cellule de tableau, contrôle lié à une propriété du document ou à des données XML. Word remplace aussi le repère dans la propriété ou dans les données ; les moteurs l'y laissent, et Word l'afficherait de nouveau à l'ouverture du document rendu.
- **Champs** : `SAVEDATE`, champ marqué comme périmé (`w:dirty`), réglage qui met à jour tous les champs (`w:updateFields`). Word les recalcule à l'ouverture, les moteurs gardent l'ancien résultat. `DOCVARIABLE` est refusé aussi : les moteurs perdent les variables du document, et Word y mettrait une erreur à la prochaine mise à jour des champs.
- **Date du jour** (`DATE`, `TIME`) : seulement si elle est verrouillée (`w:fldLock`), ou placée dans le code d'un autre champ. Dans le corps, aussi si son résultat enregistré est vide, ou si ce résultat ou son format contient [un signe étranger aux dates](#selon-le-texte-cherché).
- **XML** : préfixe autre que l'habituel pour les espaces de noms `w`, `r`, `m`, `a`, `wp`, `mc` et `v`, texte en plusieurs versions (`mc:AlternateContent`), texte dans un balisage étranger à Word (`mc:ProcessContent`), plus de 256 éléments imbriqués. Les moteurs perdent ce contenu. Word écrit lui-même en deux versions un emoji choisi dans le panneau de Windows.
- **Texte** : guide phonétique, sens d'écriture imposé, trait d'union conditionnel, tabulation d'alignement, numéro de page ou date d'un ancien format.
- **Autres** : balisage XML personnalisé, ligne de tableau masquée, document importé, sous-document, protection contre les modifications. Une protection inactive est acceptée, sauf celle qui impose le suivi des modifications : les moteurs activent alors ce suivi.

La liste vient d'essais : un contenu qui n'y figure pas et que le moteur perdrait n'est pas détecté.

Les autres modèles qui affichent la date du jour sont acceptés, mais ne sont rendus [qu'en DOCX](#pdf). Word y met la date du jour à chaque ouverture, comme dans le modèle. Un logiciel qui ne met pas les champs à jour, comme les deux moteurs, montre la date enregistrée dans le modèle.

## Mise en forme perdue par les moteurs

Relevé en ouvrant puis en enregistrant une propriété à la fois, avec chacune de ses valeurs. Le proxy accepte ces modèles, car leur texte est intact.

- **Traits** : une bordure pointillée, double ou ondulée devient une ligne simple, de même épaisseur et de même couleur, sans ombre. Un soulignement devient simple aussi, et perd sa couleur.
- **Caractères** : bordure, contour, ombre, relief, gravure, animation, halo, reflet, effet 3D, point d'accentuation, largeur imposée ou étirée, crénage, variantes des lettres et des chiffres.
- **Paragraphes** : coupure de mots interdite, retraits en miroir, justification répartie ou arabe, alignement vertical dans la ligne, sens du texte, barre verticale, réglages propres aux langues d'Asie.
- **Listes** : une puce en image devient la puce ordinaire du même niveau.
- **Cellules** : diagonales, texte ajusté à la largeur ou réparti sur la hauteur.
- **Tableaux** : bordures intérieures d'une mise en forme conditionnelle, hauteur réduite d'une ligne vide, distinction entre plusieurs lignes de titre, colonnes de droite à gauche.
- **Champs** : verrou (`w:fldLock`), qui empêche Word de les mettre à jour.
- **Pages** : alignement vertical, bac de l'imprimante, sens d'écriture vertical ou de droite à gauche, report des notes de fin à la section suivante.
- **Document** : variables, affichage du fond de page, polices incorporées, lien entre deux zones de texte.
- **Réglages** : impression en livret ou à deux pages par feuille, réglages fins de la ponctuation et des bordures de page, plupart des réglages de compatibilité avec d'anciennes versions de Word.
- **Images** : BMP et TIFF deviennent des JPEG, un peu moins nets, et la copie en PNG d'une image SVG est refaite. Euro-Office change aussi EMF et WMF en SVG, avec une copie en PNG. PNG, JPEG et GIF restent identiques.
- **Écrits autrement** : un caractère spécial devient une lettre dans sa police, et un dessin VML, comme un filigrane, une forme plus récente.

## Piège de pywin32

En liaison tardive, pywin32 ignore sans erreur tout argument placé après un argument omis. `Find.Execute(FindText=…, ReplaceWith=…, Replace=2)` renvoie `True` et ne remplace rien ; `Documents.Open(FileName=…, ReadOnly=True)` ouvre en écriture. Constaté avec les versions 308, 310, 311 et 312 ; un correctif attend depuis 2023 ([pywin32#2150](https://github.com/mhammond/pywin32/pull/2150)). PowerShell n'a pas ce défaut.

L'application cliente de test passe donc tous ses arguments par position, sans en sauter. Une application réelle écrite avec pywin32 peut avoir ce défaut avec Word aussi : le vérifier avant d'accuser l'adaptateur.
