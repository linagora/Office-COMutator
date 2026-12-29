# Constats

Relevés du 22 au 29 décembre 2026. Tout ce qui n'a pas été testé est signalé comme tel.

## Résultat de la porte G4

Dans la VM Windows, l'application cliente, changée d'une ligne, fait avec chacun des deux moteurs le travail qu'elle fait avec Word. Elle le fait dix fois de suite, à cinq en même temps, et malgré des pannes. Tous ses documents sont conformes, et Word ne démarre pas.

```console
$ scripts/phase4.sh onlyoffice
138/138 fichiers conformes en tout.
$ scripts/phase4.sh euro-office
138/138 fichiers conformes en tout.
$ scripts/phase4.sh word
60/60 fichiers conformes en tout.
```

| Ce que le PRD demande | Résultat |
|---|---|
| Trois documents corrects sur trois | **Oui**, dans chacune des [dix séries](#dix-séries-de-suite), en DOCX et en PDF |
| Aucun Word pendant l'exécution | **Oui** : la commande échoue si Word tourne pendant une série ou après un essai |
| Erreurs explicites | **Oui** : [celles de Word](#pannes-et-erreurs-rejouées) quand il en a une, avec leur cause au journal |
| Procédure de restauration testée | **Oui** : retrait de l'adaptateur COM, puis retour à un snapshot |
| Aucun changement à l'application cliente | **Non** : une ligne change, le nom de l'objet demandé. Depuis, l'adaptateur COM peut [prendre le nom de Word](../README.md#répondre-au-nom-de-word). L'application, intacte, a alors produit [trois documents conformes sur trois](#un-logiciel-de-gestion-déquipes) avec chaque moteur |

- **Durées** : une série de trois patients prend 2 à 4 s, à peu près autant avec ONLYOFFICE qu'avec Word, et un peu plus avec Euro-Office. Le Mac n'était pas au calme ([mesures et charge](#dix-séries-de-suite)).
- **Aspect** : dans les PDF, chaque mot est à moins de 1 pt de sa place dans ceux de Word ([détail](#comparaison-avec-word)). Ce n'est vrai que du modèle de démonstration : avec d'autres, tout dépend des [polices](#modèles-publics).
- **À plusieurs** : cinq applications travaillent à la fois sans jamais mêler leurs valeurs. En tuer une ne gêne pas les autres ([détail](#plusieurs-applications-à-la-fois)).
- **Autres langages** : VBScript, PowerShell, C# et Visual Basic .NET, en 32 et en 64 bits, remplissent aussi le modèle. Avec chaque moteur, ces huit programmes ont donné chacun trois documents conformes sur trois, en DOCX et en PDF. Essai fait une fois, à la main.
- **Version essayée** : celle du commit `27c5620`, le 25 décembre, avec l'adaptateur COM que GitHub a compilé et essayé pour le même code. Les passages de la veille avaient donné les mêmes résultats. Le code du commit `236cd6a`, qui ajoute les DOTX et `Documents.Add`, les a donnés aussi, une fois avec chaque moteur.
- **Retour arrière** : les commandes retirent l'adaptateur COM après chaque passage. Il a aussi été installé dans la VM comme sur un poste, et demandé par une application. La VM est ensuite revenue en 4 s au snapshot pris juste avant. Il n'y restait ni ses deux clés de registre, ni ses réglages, ni son journal, et `Word.Application` désignait toujours Word. `scripts/phase1.sh` y est passé avec Word, dont les réponses n'ont pas changé.
- **Journaux** : comme à la porte G3, ils ne contiennent ni nom, ni valeur, ni chemin. Un fichier verrouillé, puis le service arrêté, avec ONLYOFFICE :

```json
{"object":"Document","member":"SaveAs2","result":"0x800A14E9","message":"Fichier impossible à remplacer : déjà ouvert, ou protégé.","seconds":0.103,"time":"2026-12-25T13:47:52.726+00:00","process":12632}
{"object":"Document","member":"SaveAs2","result":"0x800706BA","message":"Le proxy ne répond pas depuis 30 secondes : ConnectFailure.","seconds":30.2,"time":"2026-12-25T13:48:31.119+00:00","process":3416}
```

Écarts avec Word : la matrice les [résume en un tableau](compatibility-matrix.md#en-bref). Les deux principaux : toute demande qui n'a pas été comparée à Word est refusée, et la mise en page d'un PDF dépend des polices que possède le moteur.

**Recommandation : Go pour essayer une première vraie application, avec ses modèles. No-Go pour remplacer Word sans cet essai.** Une application convient si :

1. elle peut changer le nom qu'elle demande. Depuis, l'adaptateur COM peut aussi [prendre celui de Word](../README.md#répondre-au-nom-de-word) ;
2. elle n'est pas compilée avec la bibliothèque de types de Word ;
3. ses appels COM sont [pris en charge](compatibility-matrix.md#en-bref). [Une commande](../README.md#vérifier-ses-scripts) trouve ceux qui manquent dans un script. Sinon, le [journal](../README.md#lire-le-journal) de l'adaptateur COM les nomme ;
4. [`scripts/try-templates.sh`](../README.md#essayer-ses-modèles) accepte ses modèles ;
5. les polices de ces modèles sont [ajoutées au moteur](../README.md#ajouter-des-polices), si la mise en page compte.

Risques qui restent :

- **Appels manquants** : trois applications écrites par d'autres ont été essayées, [docx2pdf](#une-application-écrite-pour-word), [Elexis](#un-logiciel-de-cabinet-médical) et [Teamworks](#un-logiciel-de-gestion-déquipes). Les deux premières ouvrent un document et l'enregistrent en PDF, sans rien y remplacer. Avec docx2pdf, chaque moteur a converti 34 documents sur 44, et la cause des dix refus est au journal. Teamworks remplit, enregistre et imprime ses modèles. Un [script AutoIt](#un-script-autoit) et une [macro enregistrée](#une-macro-enregistrée), faits pour l'essai, marchent aussi, mais trois instructions de plus changent dans la macro. Les signets, les champs et les tableaux manquent encore.
- **Vrais modèles** : seuls les neuf exemples de Teamworks ont été essayés, et aucun modèle d'une organisation. Sur quarante [modèles publics](#modèles-publics), six sont refusés, et sept autres ne s'enregistrent qu'en DOCX.
- **Contenus jamais essayés** : les moteurs perdent ou dessinent mal certains contenus, sans erreur. Les cas trouvés sont refusés, comme certains [graphiques, symboles et images](#limites-constatées), ou corrigés, comme des cases à cocher devenues « $ » dans un PDF ([#60](https://github.com/linagora/Office-COMutator/issues/60)). Cette liste vient d'essais, et les contrôles d'un PDF lisent son texte, pas ses dessins. Il faut donc relire les premiers documents tirés de chaque modèle.
- **Vraies imprimantes** : aucune n'a encore été essayée. L'[impression](#limpression) ne l'a été qu'avec des imprimantes qui écrivent dans un fichier.
- **Applications compilées** avec la bibliothèque de types de Word : elles ne marchent pas. Essayé en C# : l'objet `Application` est créé, puis l'application reçoit l'erreur `0x80004002`, car les interfaces de l'adaptateur COM ont d'[autres identifiants](adr/0006-nom-de-word-sur-demande.md). VB6 n'a pas été essayé.
- **Postes** : la VM est en ARM64. Sur x64, l'adaptateur COM n'a été essayé qu'avec un faux moteur. Il ne l'a été ni sous Windows 10, ni avec Smart App Control, qui peut bloquer un programme non signé.
- **Charge** : jamais plus de six applications à la fois, sur un seul poste.
- **Mise en production** : il manque le chiffrement du réseau, un jeton par poste, un programme d'installation et une signature.
- **Droit** : deux points de [licence](#licences) sont à faire confirmer par un juriste.

## Résultat de la porte G3

Dans la VM Windows, avec l'adaptateur COM et chacun des deux moteurs, l'application cliente de la phase 1 produit trois DOCX et trois PDF conformes à la référence. Une seule de ses lignes change, le nom de l'objet demandé. Word est installé, mais ne démarre pas.

```console
$ scripts/phase3.sh onlyoffice
documents produits en 7.4 s
3/3 documents conformes, PDF compris, dans artifacts/phase3/onlyoffice
$ scripts/phase3.sh euro-office
documents produits en 10.0 s
3/3 documents conformes, PDF compris, dans artifacts/phase3/euro-office
```

| | ONLYOFFICE Docs Community | Euro-Office |
|---|---|---|
| Documents conformes, DOCX et PDF | 3/3 | 3/3 |
| Appels COM, les mêmes que Word a reçus | 72/72 | 72/72 |
| Création de l'objet `Application` | 0,6 à 2,2 s | 1,6 à 3,5 s |
| Les trois patients, de cette création à `Quit` | 3,7 à 8,5 s | 8,4 à 72 s |
| Toute la commande, images déjà construites | 20 à 151 s | 29 à 211 s |

- **Durées** : trois essais par moteur, tous conformes, sur un M4 Pro que d'autres travaux chargeaient beaucoup. Leurs écarts viennent sans doute de là : cela n'a pas été vérifié sur un Mac au repos.
- **Programme** : celui que GitHub a compilé et essayé, pris comme le dit la [procédure](windows-setup.md#4-produire-les-documents-avec-ladaptateur-com).
- **Contrôle** : le même que pour Word et pour la porte G2. La commande vérifie aussi la suite des appels COM, et qu'aucun `WINWORD.EXE` n'apparaît.
- **Échecs essayés dans la VM** : si Word est déjà ouvert, la commande refuse de partir. Si une valeur est fausse, elle nomme le DOCX et le PDF en cause.
- **Échecs essayés sur GitHub**, avec un faux moteur : service absent, Word qui démarre pendant l'essai, adaptateur COM déjà installé, essai interrompu net.
- **Échec de Parallels** : un septième lancement s'est arrêté avant de commencer, sur l'erreur de `prlctl` que dit la [préparation de la VM](windows-setup.md). Relancé, il est passé.
- **Réseau** : pendant l'essai, le proxy ne répond qu'à l'adresse du Mac dans le réseau de Parallels, et refuse une demande sans jeton.
- **Retour arrière** : après chaque essai, réussi ou non, les deux clés, les réglages et le journal ont quitté la VM. Tout le registre du compte et des logiciels, soit 468 000 clés dont 116 illisibles, a été relevé avant et après les deux derniers essais. Il n'y reste aucune clé de l'adaptateur COM, et les douze changements viennent de Windows ou de Parallels.
- **Word répond comme avant** : `scripts/phase1.sh` passe toujours, et `git diff` ne montre aucun changement dans ses réponses.
- **Journaux** : celui de l'adaptateur COM a une ligne par appel, plus une pour la création de l'objet, soit 73, toutes `ok`. Ni lui ni celui du proxy ne contiennent de nom, de valeur ou de chemin. Ouverture et premier remplacement, avec ONLYOFFICE :

```json
{"object":"Documents","member":"Open","result":"ok","seconds":1.154,"time":"2026-12-24T09:16:37.356+00:00","process":7940}
{"object":"Find","member":"Execute","result":"ok","seconds":0.047,"time":"2026-12-24T09:16:37.439+00:00","process":7940}
```

Écarts connus avec Word : ceux de la [porte G2](#résultat-de-la-porte-g2), auxquels s'ajoutent quelques [codes d'erreur](compatibility-matrix.md#erreurs) et l'application cliente [tuée](#adaptateur-com), après laquelle l'adaptateur COM s'arrête alors que Word reste ouvert.

**Recommandation : Go pour la phase 4.** Risques qui restent :

- Une seule application a été essayée avec les vrais moteurs, celle de démonstration, écrite avec pywin32. Depuis, [docx2pdf](#une-application-écrite-pour-word), un [script AutoIt](#un-script-autoit), une [macro enregistrée](#une-macro-enregistrée), jouée en VBScript, [Elexis](#un-logiciel-de-cabinet-médical) et [Teamworks](#un-logiciel-de-gestion-déquipes) l'ont été aussi. Une application compilée avec la bibliothèque de types de Word, en VB6 ou en .NET, peut l'appeler autrement. PowerShell n'a été essayé qu'avec un faux moteur. Tous l'ont été depuis, sauf VB6, à la [porte G4](#résultat-de-la-porte-g4).
- L'application doit pouvoir changer le nom qu'elle demande. Le PRD veut « zéro changement au client » à la phase 4. Avec un [nom propre à l'adaptateur COM](adr/0004-nom-propre-a-l-adaptateur-com.md), une ligne change : cet écart est accepté. Depuis, il peut aussi [prendre celui de Word](../README.md#répondre-au-nom-de-word).
- Aucun vrai modèle n'a été essayé, seulement des [modèles publics](#modèles-publics). Depuis, les neuf exemples de [Teamworks](#un-logiciel-de-gestion-déquipes) l'ont été aussi.
- La VM est en ARM64. Sur un Windows x64, l'adaptateur COM n'a été essayé qu'avec un faux moteur.

## Résultat de la porte G2

Par l'API du proxy, chacun des deux moteurs produit trois DOCX et trois PDF conformes à la référence, sans COM ni Word.

```console
$ scripts/phase2.sh onlyoffice
3/3 documents conformes, PDF compris, dans artifacts/phase2/onlyoffice
$ scripts/phase2.sh euro-office
3/3 documents conformes, PDF compris, dans artifacts/phase2/euro-office
```

| | ONLYOFFICE Docs Community | Euro-Office |
|---|---|---|
| Documents conformes, DOCX et PDF | 3/3 | 3/3 |
| Tests du service | 83/83 | 83/83 |
| Les trois patients, par l'API | 1,3 à 2,2 s | 2,3 à 4,1 s |
| Toute la commande, images déjà construites | 8 à 15 s | 8 à 16 s |

- **Durées** : sur un M4 Pro, un moteur à la fois. Elles varient avec les autres travaux du Mac.
- **Contrôle** : le même que pour Word à la phase 1. Le texte est exactement celui du modèle rempli, et le DOCX garde le titre, le gras et le tableau.
- **Échecs essayés** : si une valeur est fausse, ou si l'exemple s'arrête en route, la commande échoue et garde le journal.
- **Nettoyage** : après une réussite comme après ces deux échecs, il ne reste ni conteneur, ni volume, ni fichier temporaire.
- **PDF comparés à ceux de Word**, à la main, par la position de chaque ligne : mêmes lignes, à 0,4 mm près.
- **Journal** : une ligne par opération, sans valeur ni nom, dans `artifacts/phase2/`. Pour un patient, avec ONLYOFFICE :

```json
{"time": "2026-12-23T08:52:03.593+00:00", "operation": "open", "session": 1, "document": 1, "bytes": 2475, "result": "ok", "seconds": 0.217}
{"time": "2026-12-23T08:52:03.611+00:00", "operation": "replace", "session": 1, "document": 1, "count": 3, "result": "ok", "seconds": 0.017}
{"time": "2026-12-23T08:52:03.622+00:00", "operation": "replace", "session": 1, "document": 1, "count": 3, "result": "ok", "seconds": 0.009}
{"time": "2026-12-23T08:52:03.636+00:00", "operation": "replace", "session": 1, "document": 1, "count": 3, "result": "ok", "seconds": 0.013}
{"time": "2026-12-23T08:52:03.731+00:00", "operation": "save", "session": 1, "document": 1, "bytes": 25792, "result": "ok", "seconds": 0.093}
{"time": "2026-12-23T08:52:03.799+00:00", "operation": "save", "session": 1, "document": 1, "bytes": 32748, "missing_fonts": [], "result": "ok", "seconds": 0.065}
{"time": "2026-12-23T08:52:03.806+00:00", "operation": "close", "session": 1, "document": 1, "result": "ok", "seconds": 0.005}
```

Écarts connus avec Word :

- Certains modèles sont [refusés à l'ouverture](compatibility-matrix.md#modèles-refusés-à-louverture), dont ceux qui contiennent un contrôle lié à des données ou un emoji choisi dans le panneau de Windows. D'autres ne s'enregistrent [qu'en DOCX](compatibility-matrix.md#pdf), dont ceux qui affichent la date du jour.
- Une partie de la [mise en forme](compatibility-matrix.md#mise-en-forme-perdue-par-les-moteurs) se perd, et les apostrophes droites d'une valeur restent droites.
- Les moteurs peuvent perdre un contenu qui n'a pas été essayé. Rien ne le signale alors.
- Un repère présent des centaines de fois est [lent à remplacer](#limites-constatées), jusqu'à une erreur.

La suite de tests dure environ 3 minutes avec ONLYOFFICE et 4 min 30 avec Euro-Office sur les [machines de GitHub](#essai-sur-amd64). La spec visait environ une minute.

**Recommandation : Go pour la phase 3.** Le proxy sait déjà répondre à tous les appels de l'application cliente qui changent un document. Les risques qui restent sont du côté de Windows :

- pywin32 lit la bibliothèque de types de Word. Risque levé depuis : l'adaptateur COM [décrit ses types](compatibility-matrix.md#appels-de-lapplication-cliente) lui aussi.
- Une application compilée avec cette bibliothèque, en VB6 ou en .NET, peut appeler Word par un autre chemin que pywin32. Essayé depuis en C# : elle reçoit une [erreur nette](#résultat-de-la-porte-g4).
- La VM est en ARM64, alors que les postes réels sont sans doute en x64. Risque levé depuis : l'adaptateur COM [démarre sur les deux](#adaptateur-com), depuis des applications de 32 et de 64 bits.
- La connexion de la VM au service n'est pas testée. Risque levé depuis, par la [porte G3](#résultat-de-la-porte-g3).
- Le modèle d'essai est simple. Sur quarante [modèles publics](#modèles-publics), six sont refusés et sept ne s'enregistrent qu'en DOCX. Il reste à passer de vrais modèles, vidés de toute donnée. [Une commande](../README.md#essayer-ses-modèles) le fait, sans attendre l'adaptateur COM.

## Résultat de la porte G1

L'application cliente pilote Word et produit les trois documents attendus, en DOCX et en PDF. Deux générations donnent les mêmes DOCX, aux dates et aux identifiants aléatoires de Word près.

- Texte, gras, titre et tableau conformes pour les trois documents, avec le même contrôle que pour les moteurs.
- Sur le document comparé à l'écran, Word et les deux moteurs donnent les mêmes retours à la ligne et la même mise en page.
- Trois DOCX et trois PDF en 9 à 14 secondes, démarrage de Word compris.
- Appels, erreurs et écarts avec les moteurs : [compatibility-matrix.md](compatibility-matrix.md).

## Résultat de la porte G0

Un conteneur produit trois DOCX personnalisés avec chacun des deux moteurs, sans COM ni interface.

| | ONLYOFFICE Docs Community | Euro-Office |
|---|---|---|
| Version | 10.0.0.1 | 9.3.10 |
| Licence | AGPL-3.0, [termes additionnels](#licences) (§7) | AGPL-3.0, termes additionnels dans l'en-tête de cinq scripts repris d'ONLYOFFICE |
| Tests du moteur | 8/8 | 8/8 |
| Documents conformes | 3/3 | 3/3 |
| Durée par document | environ 0,3 s | 0,5 à 0,8 s |
| Image finale (image d'origine) | 936 Mo (3,15 Go) | 911 Mo (4,23 Go) |

Mesures en arm64 sur un M4 Pro, les deux moteurs tournant en même temps.

## Essai sur amd64

La suite complète passe avec les deux moteurs, à chaque PR, sur les machines gratuites de GitHub (Ubuntu 26.04 x64, 4 processeurs, 16 Go de mémoire, Docker 29.4.2, Compose 5.1.3).

| | ONLYOFFICE Docs Community | Euro-Office |
|---|---|---|
| Tests du service | 83/83 | 83/83 |
| Documents conformes, DOCX seulement | 3/3 | 3/3 |
| Durée totale, construction des images comprise | 4 min 16 | 5 min 44 |
| Dont les tests | 3 min 07 | 4 min 26 |
| Place prise sur le disque | 4 Go | 5 Go |
| Image finale | 918 Mo | 895 Mo |

- Ces durées sont celles d'un seul passage. Elles varient d'une minute environ d'un passage à l'autre.
- Le texte des PDF n'y est pas relu, faute d'outil : seuls leur validité et leur nombre de pages sont contrôlés.
- GitHub annonce [14 Go de disque](https://docs.github.com/en/actions/reference/runners/github-hosted-runners) pour ces machines. Celles de l'essai en avaient 86 de libres.
- Second essai, avec un test cassé exprès pour Euro-Office : sa suite a échoué sur ce seul test, et celle d'ONLYOFFICE est restée verte.

## Gros documents

Mesures sur le M4 Pro, un document et un moteur à la fois, avec les limites par défaut.

| Modèle | Moteur | Ouverture | Remplacement | DOCX | PDF | Mémoire du moteur, au plus |
|---|---|---|---|---|---|---|
| 50 Mo d'images | ONLYOFFICE | 0,7 s | moins de 0,1 s | 1,2 s | 0,7 s | 0,4 Go |
| | Euro-Office | 0,9 s | moins de 0,1 s | 1,5 s | 0,7 s | 0,4 Go |
| 500 000 mots, 1 059 pages | ONLYOFFICE | 2,5 s | 0,9 s | 0,4 s | 9,4 s | 0,8 Go |
| | Euro-Office | 2,9 s | 2,2 s | 0,4 s | 8,8 s | 2,8 Go |
| 1 million de mots | ONLYOFFICE | 5,2 s | 1,7 s | 0,7 s | 19,6 s | 1,4 Go |
| | Euro-Office | 5,3 s | panne | | | 4 Go, la limite |
| 2,5 millions de mots | ONLYOFFICE | 12,7 s | 6,1 s | 2,1 s | 49,2 s | 3,2 Go |

- Les valeurs par défaut sont confirmées. Un modèle de 450 Mo une fois décompressé, plein d'images BMP, s'ouvre en 7 s avec 0,9 Go. Vingt documents ordinaires, de [90 à 150 Mo chacun](adr/0002-un-moteur-allume-par-document.md), tiennent dans 4 Go.
- Vingt documents de 50 Mo n'y tiendraient pas, d'après la mémoire mesurée pour un seul. Un site qui en traite de tels doit donner plus de mémoire au moteur, ou limiter davantage les documents ouverts.
- Le texte compte bien plus que la taille du fichier. S'il épuise la mémoire, le moteur de ce document s'arrête et l'appelant reçoit une erreur de panne ; les autres documents restent ouverts.
- Le PDF de 2,5 millions de mots approche des 60 s que permet `COMUTATOR_MAX_OPERATION_SECONDS`. Augmenter ce réglage pour de tels documents. Par COM, cela ne suffit pas : l'adaptateur COM n'attend jamais un enregistrement plus de 70 secondes. Aucune machine plus lente n'a été essayée.
- Le proxy n'a pas dépassé 0,1 Go.

## Adaptateur COM

Avec lui, l'application cliente de démonstration, changée d'une seule ligne, ou inchangée s'il [répond au nom de Word](../README.md#répondre-au-nom-de-word), fait les mêmes 72 appels qu'avec Word, à un détail près : Word décrit le document ouvert comme un objet COM quelconque. Elle écrit six fichiers, dont le contenu est exactement celui que rend le proxy. Ses tests passent sur les machines gratuites de GitHub, à chaque PR, avec le vrai proxy devant un faux moteur. Les vrais moteurs ne sont essayés avec lui que dans la VM, aux portes [G3](#résultat-de-la-porte-g3) et [G4](#résultat-de-la-porte-g4), puis avec [d'autres applications](#une-application-écrite-pour-word).

| | Windows Server 2025, x64 | Windows 11 25H2, ARM64 |
|---|---|---|
| Tests | 77/77 | 77/77 |
| Création de l'objet `Application` | 0,1 s | 0,3 à 0,5 s |
| Lecture d'une propriété, journal compris | 0,4 ms | 0,4 à 0,9 ms |
| Documents d'un patient, avec le faux moteur | 0,03 à 0,04 s | 0,05 à 0,15 s |
| Ouverture d'un modèle de 50 Mo, avec le faux moteur | 0,1 à 0,2 s | 0,2 à 0,3 s |
| `Quit` | 3 ms | 5 à 9 ms |
| Arrêt après une application cliente tuée | 0,6 à 1,2 s | 0,6 à 1,2 s |
| Arrêt quand elle lâche ses objets sans `Quit` | 0,6 s | 0,6 s |
| Mémoire | 31 Mo, et jusqu'à 235 Mo avec ce modèle | 57 Mo, et jusqu'à 260 Mo |

- **Son inscription n'ajoute que ses deux clés de registre et leurs sous-clés, et son retrait n'en laisse aucune.** Relevé de tout le registre du compte et des logiciels, soit près de 600 000 clés : les autres changements sont ceux que Windows y fait sans cesse. Son emploi n'en laisse pas non plus, car il ne cherche pas le proxy web de Windows. Sinon, Windows garderait deux clés au nom du programme, hors du compte : `PocWord_RASAPI32` et `PocWord_RASMANCS`.
- VBScript et PowerShell, en 64 et en 32 bits, produisent les mêmes fichiers que l'application cliente, écrite avec pywin32. Les deux machines ont .NET Framework 4.8.1.
- **Il répond comme Word ou refuse, sauf dans quelques cas que dit la [matrice](compatibility-matrix.md).** Word et lui ont reçu les mêmes 1 195 questions : valeurs vides ou d'un autre type, dates, noms de fichiers, partages réseau, formats, fermetures. 833 réponses sont identiques, et 330 demandes sont refusées. Les 32 autres sont surtout des codes d'erreur, et des fenêtres que Word ouvre. Les réponses de Word sont dans `tests/word_answers.jsonl`, et un test les compare à celles de l'adaptateur COM à chaque PR.
- **D'une date, Word fait le texte que donne Windows** avec les réglages régionaux du compte (`VarBstrFromDate`). C'est vrai des 32 dates essayées, impossibles comprises. La langue que l'application cliente annonce n'y change rien : dix ont été essayées, dont une inconnue de Windows. Le compte et le système étaient tous deux en français.
- **Compilé pour toutes les architectures (« AnyCPU »), il ne répond pas** : l'application cliente attendait encore au bout de 25 s, quand l'essai s'est arrêté. Ce programme s'annonce en 32 bits, s'exécute en 64, et Windows ne reconnaît pas celui qu'il a lancé. Compilé pour x86, il marche sur les deux machines ; compilé pour ARM64, il ne démarre pas sur x64.
- Les SDK de .NET 8, 9, 10 et 11 le compilent. Le programme fait environ 50 Ko.
- Sans la description des types, pywin32 ne sait pas appeler `Quit`, ni celui de Word ni celui de l'adaptateur COM.
- **Une coupure ne change ni les réponses, ni les documents.** Chaque demande de l'application cliente de démonstration a été coupée avant, puis après son exécution. Les six fichiers sont les mêmes, et aucun remplacement n'est fait deux fois.
- **Quand l'application cliente est tuée, l'adaptateur COM s'arrête en une seconde environ.** Il surveille lui-même le processus qui l'appelle, car Windows ne le prévient qu'au bout de six à sept minutes. Un réglage de Windows, `COMGLB_FAST_RUNDOWN`, ne suffisait pas : quand l'application était tuée pendant un appel, l'arrêt venait jusqu'à quatre minutes plus tard. Chaque fois, 28 applications ont été tuées sur chaque machine.
- **Quand le service est arrêté, l'appel en cours échoue au bout de 30 secondes**, comme si Word s'était arrêté. Si le réseau devient muet, sans couper la connexion, il faut d'abord attendre la réponse 70 secondes, donc 100 en tout. Une réponse trop lente est redemandée une fois. D'après le code, un appel dure 200 secondes au pire.

## Dix séries de suite

`scripts/phase4.sh` lance dix fois de suite l'application cliente dans la VM, avec le même service, puis fait faire le même travail à Word. Essai du 25 décembre 2026, avec trois patients par série. Les durées, prises dans l'application cliente, sont en secondes : la médiane, puis la plus courte et la plus longue.

| | ONLYOFFICE Docs Community | Euro-Office | Word |
|---|---|---|---|
| Fichiers conformes, DOCX et PDF | 60/60 | 60/60 | 60/60 |
| Une série, de la création de l'objet `Application` à `Quit` | 2,5 (2,3 à 3,8) | 3,2 (3,0 à 4,3) | 2,6 (2,4 à 4,3) |
| Création de cet objet | 0,78 (0,60 à 1,73) | 0,56 (0,48 à 1,15) | 1,08 (0,87 à 2,68) |
| Ouverture des trois modèles | 0,69 (0,65 à 0,88) | 1,62 (1,44 à 1,76) | 0,34 (0,26 à 0,67) |
| Les neuf remplacements | 0,17 (0,16 à 0,20) | 0,16 (0,15 à 0,20) | 0,05 (0,04 à 0,09) |
| Les trois DOCX | 0,35 (0,31 à 0,41) | 0,28 (0,24 à 0,33) | 0,16 (0,14 à 0,28) |
| Les trois PDF | 0,27 (0,24 à 0,35) | 0,36 (0,34 à 0,42) | 0,51 (0,46 à 1,15) |
| Mémoire du moteur, première et dixième série | 164 et 164 Mio | 171 et 171 Mio | |
| Charge du Mac, qui a 14 cœurs | 7 | 9 à 12 | 6 à 9 |

- **Avec ONLYOFFICE, une série prend à peu près le même temps qu'avec Word. Avec Euro-Office, de 0,4 à 1,2 s de plus.** Ce sont trois passages : ceux de la veille, sur un Mac plus chargé, ont donné 3,2 puis 2,1 s avec ONLYOFFICE, 3,9 puis 3,2 s avec Euro-Office, 3,5 puis 2,0 s avec Word. Ouvrir un modèle est plus long qu'avec Word, obtenir l'objet `Application` est plus court.
- **Le service ne garde rien** : après chaque série, ni session, ni document ouvert. Sa mémoire n'augmente pas. Docker compte dans celle du moteur les fichiers que Linux garde en cache : sans eux, il en reste 22 Mo. Le proxy prend 20 Mio.
- **Word ne démarre jamais** pendant les séries d'un moteur, ni entre elles.
- **Échec essayé dans la VM** : avec un chiffre faux dans le téléphone d'un patient de la deuxième série, les séries suivantes ont lieu, la commande nomme le DOCX et le PDF de ce patient, puis échoue.
- **Programme** : celui que GitHub a compilé et essayé, comme à la porte G3.

## Comparaison avec Word

`scripts/phase4.sh` fait ouvrir par Word chaque DOCX d'un moteur, et compare la place de chaque mot à celle de la [référence](windows-setup.md#3-produire-la-référence). Essai du 25 décembre 2026, sur les dix séries de chaque moteur, soit 60 DOCX et 60 PDF :

- Word ouvre tous les DOCX, et y lit le même texte et le même nombre de pages que dans la référence.
- Chaque mot est à la même page et presque à la même place. Les deux moteurs ont exactement les mêmes écarts :

  | PDF comparé à celui de la référence | Mot le plus déplacé |
  |---|---|
  | Produit par un moteur | 0,72 pt |
  | Tiré par Word du DOCX d'un moteur | 0,28 pt |
  | Tiré par Word du DOCX de la référence | 0,00 pt |

- La commande refuse donc un mot à plus de 1 pt de sa place, soit 0,35 mm. Elle mesure les quatre bords de l'encre du mot. Elle accepte le même écart pour la taille des pages : 595,30 × 841,90 pt avec les moteurs, 595,32 × 841,92 pt avec Word.

Pour savoir si Word répare un document sans le dire, il en a aussi ouvert cinq, abîmés exprès, avec les réglages de la commande :

| DOCX | Réponse de Word |
|---|---|
| Corps tronqué, balise jamais fermée, ligne de tableau sans cellule | Erreur `0x800A1401` |
| Fichier coupé | Erreur `0x800A16A0` |
| Styles absents | Aucune erreur, même texte, mais un mot à 381 pt de sa place |

La commande refuse les cinq. Elle voit même le dernier deux fois : une partie manque, et les mots ne sont plus à leur place.

## Plusieurs applications à la fois

`scripts/phase4.sh` fait aussi travailler ensemble cinq applications clientes, chacune avec ses patients, puis recommence à côté d'une sixième, tuée en plein travail. Essai du 25 décembre 2026. Le second chiffre est celui de l'essai avec la sixième :

| | ONLYOFFICE Docs Community | Euro-Office |
|---|---|---|
| Fichiers conformes, avec les seules valeurs de leur application | 26/26, puis 26/26 | 26/26, puis 26/26 |
| Appels en cours au même moment, au plus | 4, puis 5 | 5, puis 5 |
| Documents encore ouverts quand la première application quitte | 3, puis 4 | 4, puis 4 |
| Durée du travail, par rapport à celle d'une application seule | 1,7 fois, puis 1,7 à 1,9 | 1,3 à 1,4 fois, puis 1,3 à 1,4 |
| Fichiers laissés par l'application tuée, tous conformes | 2 sur 6 | 2 sur 6 |
| Mémoire du moteur après l'essai | 166 Mio, puis 166 | 172 Mio, puis 21 |

- **Une application tuée ne gêne pas les autres** : son adaptateur COM s'arrête, et sa session disparaît du service.
- **Les objets `Application` demandés en même temps sont créés l'un après l'autre.** La dernière des cinq applications attend le sien 3,3 s avec ONLYOFFICE, 2,8 s avec Euro-Office. Le proxy y met au plus 25 ms : ce temps passe dans Windows et dans l'adaptateur COM. L'essai attend donc que chacune ait le sien, puis les fait commencer à 0,2 s d'écart. Sinon, elles fermeraient parfois leurs documents ensemble, et aucune ne quitterait à côté d'un document ouvert.
- **Le proxy ne gardait que cinq connexions en attente**, le réglage par défaut de Python 3.12. Sur vingt connexions demandées au même instant, une était coupée par Docker Desktop, et neuf attendaient une à deux secondes. L'adaptateur COM renvoie une demande coupée : l'application cliente n'y voyait qu'un retard. Le proxy en garde maintenant 1024.
- **Échec essayé dans la VM** : quand les patients de deux applications sont échangés, la commande refuse les documents de ces deux applications, et aucun autre, puis échoue.

## Pannes et erreurs rejouées

`scripts/phase4.sh` rejoue enfin dans la VM, avec les vrais moteurs, des pannes et des erreurs. Les réponses de Word viennent de `tests/word_answers.jsonl`. Essai du 25 décembre 2026 : les deux moteurs donnent les mêmes réponses.

| Panne ou erreur | Réponse de Word | Avec l'adaptateur COM |
|---|---|---|
| Modèle absent | `0x800A1436` | La même, et le document suivant s'ouvre |
| Texte introuvable dans le modèle | `False`, sans erreur | La même, et le document enregistré ensuite est conforme |
| Fichier de sortie verrouillé, en DOCX | `0x800A14E9` | La même. Le fichier verrouillé ne change pas, et le document s'enregistre sous un autre nom |
| Fichier de sortie verrouillé, en PDF par `SaveAs2` | `0x800A1066` | De même |
| Fichier de sortie verrouillé, en PDF par `ExportAsFixedFormat` | `0x80004005` | De même |
| Service arrêté pendant un enregistrement | `0x800706BA`, si Word s'arrête | La même, au bout de 30 s, sans fichier incomplet |
| Service arrêté avant la demande de l'objet `Application` | sans objet | `0x800706BA`, au bout de 30 à 31 s |

- **Après le retour du service**, une nouvelle application travaille normalement : ses six fichiers sont conformes, avec chaque moteur.
- **Relancée aussitôt après avoir été tuée**, l'application cliente travaille normalement, à côté de l'adaptateur COM de la première, qui s'arrête : ses six fichiers sont conformes aussi.
- **Aucun processus ne reste** après ces essais.

## Modèles publics

Essai du 25 décembre 2026, avec [`scripts/try-templates.sh`](../README.md#essayer-ses-modèles), sur quarante modèles publiés par des administrations, des universités et d'autres organismes, dont trente-deux en français. Un seul est un DOTX. Aucun n'est dans ce dépôt. Les deux moteurs donnent le même relevé, au mot près.

| Ce que rend le service | Modèles |
|---|---|
| DOCX et PDF | 27 |
| DOCX seulement | 7 |
| Aucun document | 6 |

Le service s'arrête à la première cause qu'il trouve. Un même modèle peut donc en avoir d'autres, que ce tableau ne compte pas :

| Cause du refus | Ce qui est refusé | Modèles |
|---|---|---|
| Symbole de Wingdings 2 (2), Symbol (1) ou Webdings (1) | PDF | 4 |
| Champ que Word recalcule pour un PDF, comme `REF` | PDF | 2 |
| Commentaire | PDF | 1 |
| Ligne de tableau masquée, toujours chez le même éditeur | tout | 3 |
| Contrôle de contenu lié à des données | tout | 1 |
| Protection contre les modifications | tout | 1 |
| Trait d'union conditionnel | tout | 1 |

- **Repères** : 264 remplacés sur 266. Les deux autres sont une consigne de plus de 255 caractères et une consigne qui contient un lien. Six modèles n'ont aucun repère : un mot y a été remplacé.
- **Contenu** : dans les 34 documents enregistrés, le texte, les tableaux, les images, les listes, les champs, les notes et les signets sont ceux du modèle.
- **Mise en forme** : comparée le 24 décembre, caractère par caractère, styles compris, pour les 33 modèles au format DOCX. Dix-sept n'ont rien perdu. Les seize autres ont perdu un détail ou plusieurs :
  - crénage (8), hauteur réduite d'une ligne de tableau vide (6), traits d'un style de tableau (3) ;
  - distinction entre plusieurs lignes de titre (2), traits pointillés devenus pleins (1) ;
  - autre [réglage](compatibility-matrix.md#mise-en-forme-perdue-par-les-moteurs) (5).
- **Données XML** : 20 de ces 33 modèles en contiennent, ajoutées par Word ou par SharePoint. Elles reviennent à l'octet près.

**Avis sur le remplacement direct dans le DOCX, sans le moteur : pas pour l'instant.**

- Il rendrait au plus 6 DOCX de plus, et aucun des 13 PDF qui manquent.
- Il faudrait écrire une seconde façon de remplacer, et la comparer à Word à son tour.
- En sa faveur : le DOCX garderait toute sa mise en forme.
- De vrais modèles peuvent changer cet avis, s'ils sont souvent refusés à l'ouverture.

## Une application écrite pour Word

**[docx2pdf](https://github.com/AlJohri/docx2pdf), une application publique écrite pour Word, marche avec chacun des deux moteurs quand une seule de ses lignes change.** Elle convertit des DOCX en PDF, par `Documents.Open`, `SaveAs`, `Close` et `Quit`. 34 des 44 documents essayés sont convertis, et dix refusés pour des causes connues.

Essai du 24 décembre 2026 dans la VM : dix documents de ce projet en un seul lancement, puis un par un trente-quatre des quarante [modèles publics](#modèles-publics). Les autres sont un DOTX et cinq modèles qui renvoient à un fichier extérieur, que Word aurait pu chercher sur le réseau. Pour le refaire, une fois l'adaptateur COM [installé](../README.md#installer-ladaptateur-com) :

1. `pip install docx2pdf==0.1.8` ;
2. à la ligne 19 de `docx2pdf\__init__.py`, écrire `PocWord.Application` au lieu de `Word.Application` ;
3. `docx2pdf dossier-des-docx dossier-des-pdf`, où les deux dossiers existent. Au premier refus, il s'arrête.

| | Word | ONLYOFFICE Docs Community | Euro-Office |
|---|---|---|---|
| Documents convertis | 44/44 | 34/44 | 34/44 |
| Les dix documents de ce projet | 8,6 s | 10,6 s | 9,5 s |
| Un modèle public, durée médiane des 24 convertis partout | 5,5 s | 2,2 s | 3,0 s |

- **Dix modèles sont refusés, et le [journal](../README.md#lire-le-journal) dit pourquoi.** Les causes sont les mêmes avec les deux moteurs, et déjà connues : celles des [modèles publics](#modèles-publics). docx2pdf s'arrête alors sans appeler `Quit`, et l'adaptateur COM ferme la session à sa place.
- **Durées** : relevées pendant le même essai, sur un Mac que d'autres travaux chargeaient. Un second essai, avec le programme que GitHub a compilé et sans Word, a pris 5,5 et 9,7 s pour les dix documents, 1,7 et 2,3 s pour un modèle public. Il a donné les mêmes PDF, mot pour mot et place pour place, et les mêmes refus.
- **Les PDF des dix documents de ce projet sont ceux de Word** : chaque mot est à moins de 1 pt de sa place.
- **Le texte des modèles publics est celui de Word** : aucune lettre ni aucun chiffre ne manque dans les 24 PDF. Seuls changent le code de certaines puces, le nombre de points de quelques lignes pointillées, ce qui se répète sur les pages en plus, et deux [majuscules accentuées](compatibility-matrix.md#pdf).
- **Dans deux modèles, 45 cases à cocher vides devenaient « $ » ou « ' » dans le PDF**, avec les deux moteurs. Le texte du PDF, lui, contenait bien ☐ : seul un contrôle des dessins l'a montré. Ce défaut est corrigé ([#60](https://github.com/linagora/Office-COMutator/issues/60)) : refaits, leurs PDF n'en ont plus. Tous les autres signes des 48 PDF ont le dessin que leur donne leur police.
- **La place des mots dépend surtout des polices du moteur.** Quand il en manque une, il la remplace, et les lignes se coupent ailleurs. Les deux moteurs donnent les mêmes chiffres :

  | Modèles publics convertis | Aucune police manquante au journal | Au moins une |
  |---|---|---|
  | Modèles | 13 | 11 |
  | Mots à la même page et à la même place que dans Word, à 10 pt près | 99 % | 45 % |
  | Autre nombre de pages que dans Word | aucun | 3 : 22 au lieu de 14, 20 au lieu de 18, 9 au lieu de 8 |

  Il manque le plus souvent Calibri Light et Verdana. Un site qui tient à la mise en page doit donc [ajouter ses polices](../README.md#ajouter-des-polices).
- Aucun DOCX d'origine n'a changé, et aucune fenêtre ne s'est ouverte.
- **`SaveAs` est l'ancien nom de `SaveAs2`, et Word fait la même chose avec les deux.** Il donne les mêmes réponses aux mêmes 194 questions. Il a enregistré avec chacun les 44 documents de l'essai et trois modèles de test : les 47 PDF et les 47 DOCX sont identiques, aux dates et aux identifiants tirés au hasard près.

## Un script AutoIt

**Un script AutoIt, écrit avec la bibliothèque Word de ce langage, marche avec chacun des deux moteurs quand une seule de ses lignes change.** Il remplace 22 textes dans trois modèles, et en tire sept DOCX et sept PDF. Les DOCX ont le texte et la structure de ceux de Word. Les PDF en ont les mots, et chacun commence à sa place. Word ne démarre pas.

Essai du 25 décembre 2026 dans la VM, avec AutoIt 3.3.18.0. Il est gratuit, mais sa [licence](https://www.autoitscript.com/autoit3/docs/license.htm) n'est pas libre : il a servi depuis un dossier temporaire, et rien n'en est dans ce dépôt. Les modèles sont celui de démonstration et deux [modèles publics](#modèles-publics), une [lettre du NHS England](https://www.england.nhs.uk/wp-content/uploads/2023/02/B2012iv-patient-letter-template-appointment-reminder.docx) et une [lettre des archives nationales américaines](https://www.archives.gov/files/federal-register/write/handbook/ibr-request-letter.docx). La ligne qui change :

```autoit
; Avec Word
$oWord = _Word_Create(False)
; Avec l'adaptateur COM
$oWord = ObjCreate("PocWord.Application")
```

`_Word_Create` ne sait demander que `Word.Application`. Sans elle, `_Word_Quit` n'envoie pas `Quit` : l'adaptateur COM s'arrête quand le script lâche son objet.

| | Word | ONLYOFFICE Docs Community | Euro-Office |
|---|---|---|---|
| Fichiers conformes, en 64 puis en 32 bits | référence | 14/14, puis 14/14 | 14/14, puis 14/14 |
| Remplir un modèle, en deux ou trois documents | 6,9 à 9,9 s | 2,2 à 3,0 s | 2,9 à 4,3 s |

- **Ce que « conforme » veut dire ici** : un DOCX a le texte et la structure de celui de Word. Un PDF en a les mots, et chacun commence à 0,7 pt au plus de sa place.
- **Le contrôle de la [phase 4](#comparaison-avec-word) est plus sévère : il signale quatre des sept PDF**, ceux des deux lettres. Il mesure aussi la fin et la hauteur de chaque mot, et compare leur ordre :
  - les polices libres ont un autre dessin que celles de Microsoft : le « 1 » finit jusqu'à 1,6 pt plus loin, et le tiret bas est 1,2 pt plus haut ;
  - Word compte le logo de la première lettre comme un caractère, les moteurs non ;
  - dans cette lettre, Euro-Office écrit une zone de texte [plus tôt que Word](compatibility-matrix.md#pdf).
- **Durées** : celles du programme entier, relevées une fois par modèle. Pourquoi Word est plus lent avec ce script qu'avec la [macro](#une-macro-enregistrée) n'a pas été cherché.
- **Avec `_Word_DocAdd`**, qui crée un [nouveau document](compatibility-matrix.md#nouveau-document) d'après un DOTX, les trois mêmes modèles donnent le même résultat. De même avec `Documents.Add` en VBScript.

Fonctions de la bibliothèque `Word.au3`, d'après la [commande qui cherche les membres manquants](../README.md#vérifier-ses-scripts). Celles de la première ligne ont servi à l'essai, sauf `_Word_DocGet` et `_Word_DocSave` :

| Fonctions | Avec l'adaptateur COM |
|---|---|
| `_Word_DocOpen`, `_Word_DocAdd`, `_Word_DocGet`, `_Word_DocSave`, `_Word_DocSaveAs`, `_Word_DocExport`, `_Word_DocClose`, `_Word_Quit` | tous leurs membres sont pris en charge |
| `_Word_DocFindReplace` | de même, sauf dans la sélection (`-1`) |
| `_Word_DocAttach` | de même, sauf pour chercher un document par son texte |
| `_Word_DocPrint` | de même, sauf pour changer le sens des pages ([essai](#limpression)) |
| `_Word_DocFind`, `_Word_DocRangeSet`, `_Word_DocTableRead`, `_Word_DocTableWrite`, `_Word_DocPictureAdd`, `_Word_DocLinkAdd`, `_Word_DocLinkGet` | non : elles lisent ou changent une plage, un tableau, une image ou un lien |

## Une macro enregistrée

**Une macro écrite par l'enregistreur de Word ne marche pas telle quelle : il faut en changer trois instructions, en plus du nom demandé.** Récrite en VBScript avec ces changements, elle donne avec chacun des deux moteurs des documents conformes à ceux de Word, qui ne démarre pas.

Essai du 25 décembre 2026 dans la VM, avec les trois modèles du [script AutoIt](#un-script-autoit). Pour chacun, une macro a été enregistrée dans Word : ouvrir, remplacer, enregistrer en DOCX, exporter en PDF, fermer. Les trois instructions y sont à chaque fois :

| Dans la macro | Avec l'adaptateur COM | À écrire à la place |
|---|---|---|
| `ChangeFileOpenDirectory`, puis un nom de fichier seul | ce membre manque | le chemin entier dans `Documents.Open` et `SaveAs2` |
| `CreateBookmarks:=wdExportCreateHeadingBookmarks` | valeur refusée, à cause du [plan de navigation](compatibility-matrix.md#pdf) | `wdExportCreateNoBookmarks` |
| `ActiveWindow.Close` | ce membre manque | `ActiveDocument.Close wdDoNotSaveChanges` |

Une macro s'exécute dans Word : il fallait donc la sortir de Word. VBScript veut les arguments dans l'ordre et les constantes en nombres. Un seul programme fait le travail des trois macros. Il est le même avec Word et avec un moteur, sauf le nom de l'objet demandé :

| | Word | ONLYOFFICE Docs Community | Euro-Office |
|---|---|---|---|
| Fichiers conformes, en 64 puis en 32 bits | référence | 14/14, puis 14/14 | 14/14, puis 14/14 |
| Remplir un modèle, en deux ou trois documents | 2,3 à 3,0 s | 2,8 à 5,8 s | 3,2 à 5,8 s |

- **Conformité et durées** : jugées et relevées comme pour le script AutoIt, avec les mêmes écarts.
- **Modèle de Word 2007** : en l'enregistrant, Word propose de le convertir. La case « Maintain compatibility with previous versions of Word » a été cochée : la macro contient alors `CompatibilityMode:=12`, le mode du modèle. Un [autre mode](compatibility-matrix.md#save-et-arguments-courants), comme `15`, est refusé.
- La [commande qui cherche les membres manquants](../README.md#vérifier-ses-scripts) trouve `ChangeFileOpenDirectory` et `ActiveWindow` dans une macro exportée, mais ne lit pas la valeur d'un argument.

## Un logiciel de cabinet médical

**[Elexis](https://github.com/elexis/elexis-3-core), un logiciel libre de cabinet médical écrit pour Word, fait les PDF de ses documents avec chacun des deux moteurs, sans qu'aucune de ses lignes change.** L'adaptateur COM répond alors au nom `Word.Application`, et Word ne démarre pas. Avec ONLYOFFICE, les PDF ont tous les mots de Word, à 2,6 pt au plus de leur place, et une ligne horizontale est dessinée autrement. Euro-Office perd cette ligne.

Essai du 26 décembre 2026 dans la VM, avec Elexis 3.12 en 64 bits, sa base de démonstration et un patient fictif. Elexis remplit lui-même un DOCX, puis lance un [script PowerShell](https://github.com/elexis/elexis-3-core/blob/3.12/bundles/at.medevit.elexis.text.docx/rsc/script/win/doc2sumatraprint.ps1) qui demande `Word.Application`, ouvre le DOCX, l'enregistre en PDF et l'affiche. Les documents sont une lettre de deux pages et une feuille de laboratoire d'une page, faites avec les modèles des tests d'Elexis.

Seule l'inscription change : une clé de registre de plus, pour ce compte, donne à `Word.Application` le CLSID de l'adaptateur COM. Elle a été retirée après chaque passage. `register-as-word.cmd` ajoute [la même clé](../README.md#répondre-au-nom-de-word).

| | Word | ONLYOFFICE Docs Community | Euro-Office |
|---|---|---|---|
| PDF produits | 2/2 | 2/2 | 2/2 |
| Mots de Word | référence | tous | tous |
| Mots sur une autre page que dans Word | | aucun | 5 sur 165 dans la lettre |
| Haut de chaque mot, écart le plus grand | | 0,5 pt | 42,7 pt dans la lettre, 0,5 pt dans la feuille |
| Lignes horizontales | trait plein | cadre fin | absentes |

- **La « ligne horizontale » de Word (`o:hr`) est la seule cause d'écart avec Euro-Office.** Il lui donne une largeur nulle : elle n'est ni dans le PDF, ni dans le DOCX enregistré quand Word l'ouvre. Dans le PDF, chaque ligne prend aussi environ 2 pt de hauteur en moins. Trois lignes de la lettre restent ainsi en page 1. ONLYOFFICE l'a ajoutée en [mars](https://github.com/ONLYOFFICE/core/commit/52096d1b0) et [avril 2026](https://github.com/ONLYOFFICE/core/commit/91701ed58) ; Euro-Office la reprend dans une [PR encore ouverte](https://github.com/Euro-Office/core/pull/570).
- **En largeur**, un mot de la feuille est à 2,6 pt de sa place avec les deux moteurs : ils perdent le [crénage](compatibility-matrix.md#mise-en-forme-perdue-par-les-moteurs).
- **Durées** : non comparées. D'autres travaux saturaient le Mac pendant l'essai.
- **Ce que l'essai ne dit pas** : la base est une copie de démonstration sans tarifs ni articles, et l'impression n'a pas été demandée.

## Un logiciel de gestion d'équipes

**[Teamworks](https://www.teamworks.ovh), un logiciel libre de gestion d'équipes écrit pour Word, remplit et enregistre ses neuf modèles avec chacun des deux moteurs, sans que rien n'y change.** L'adaptateur COM répond alors au nom de Word, et Word ne démarre pas. Chaque document a le texte de la référence, à une ligne vide près, et autant de pages, de tableaux et d'images. En revanche, l'adaptateur COM n'a pas de fenêtre : depuis Teamworks, ni aperçu, ni création ou modification d'un modèle. Il n'imprimait pas non plus : c'est [fait depuis](#limpression).

Essai du 28 décembre 2026 dans la VM, avec Teamworks 2.1.3.1, pris sur son site, et sa base d'exemple, dont les personnes sont fictives. Les gestes d'une personne dans l'assistant de publipostage ont été faits par un programme : une fiche par modèle, puis trois fiches d'un coup pour l'un d'eux. Pour refaire l'essai à la main, suivre le [README](../README.md#régler-teamworks).

Avec le vrai Word, Teamworks aurait pu imprimer sur une vraie imprimante : il n'a jamais été lancé ainsi. La référence vient donc de Word, piloté par l'[application cliente qui rejoue ses appels](windows-setup.md#6-rejouer-les-appels-de-teamworks), avec les mêmes valeurs.

| | Word | ONLYOFFICE Docs Community | Euro-Office |
|---|---|---|---|
| Documents de Teamworks conformes à la référence | référence | 9/9 | 9/9 |
| Un document dans Teamworks | non essayé | 1,8 à 3,3 s | 2,5 à 4,8 s |
| Trois documents d'un coup dans Teamworks | non essayé | 4,3 et 4,7 s | 5,3 et 8,5 s |
| Les neuf modèles, appels rejoués sans Teamworks | 18,3 s | 16,8 et 17,9 s | 19,4 et 21,3 s |

Le remplissage, l'impression et l'application cliente de démonstration ont été essayés deux fois avec chaque moteur, avec les mêmes résultats : seules les durées changent.

Faits d'un coup, trois documents ne mêlent pas leurs valeurs : chacun n'a que celles de sa fiche. Pour les neuf modèles, les deux moteurs donnent les mêmes chiffres, avec Teamworks comme avec ses appels rejoués :

| Modèle | Pages | Tableaux | Images | Mots | Mots déplacés de plus de 1 pt | Plus grand écart | Ligne vide de la fin perdue |
|---|---|---|---|---|---|---|---|
| Autorisation parentale mineurs | 1 | 0 | 1 | 96 | 0 | 0,2 pt | non |
| Certificat de travail | 1 | 0 | 1 | 67 | 0 | 0,2 pt | oui |
| Confirmation d'embauche | 1 | 0 | 1 | 144 | 7 | 148,1 pt | non |
| Contrat d'engagement éducatif | 2 | 0 | 1 | 332 | 0 | 0,4 pt | oui |
| Contrat à durée déterminée | 2 | 0 | 1 | 334 | 0 | 0,4 pt | oui |
| Fiche candidature animateur | 1 | 5 | 1 | 77 | 0 | 0,2 pt | non |
| Fiche renseignements salarié | 1 | 4 | 1 | 143 | 0 | 0,2 pt | oui |
| Invitation réunion | 1 | 0 | 1 | 58 | 3 | 177,4 pt | non |
| Lettre de refus | 1 | 0 | 1 | 130 | 7 | 148,1 pt | oui |

- **Ce que « conforme » veut dire ici** : Word ouvre le document sans message, et y lit le texte, les pages, les tableaux et les images de la référence. Les mots déplacés et la [ligne vide de la fin](compatibility-matrix.md#mise-en-forme-perdue-par-les-moteurs), que les moteurs perdent parfois, sont seulement notés.
- **Dans trois lettres, le haut de l'adresse est plus à droite que dans Word**, de 5,2 cm dans deux d'entre elles et de 6,3 cm dans l'invitation. Word colle ces lignes au logo ; les moteurs les laissent alignées avec le reste de l'adresse ([cause](compatibility-matrix.md#mise-en-forme-perdue-par-les-moteurs)). Dans les deux fiches, les bords des tableaux sont 2 pt plus à droite, et leur texte est à sa place.
- **Le repère `{QUALIFICATIONS}` reste écrit dans les deux fiches**, comme avec Word : pour ces deux personnes, Teamworks n'a pas de valeur à y mettre.
- **Des DOCX nommés en `.doc`** : Teamworks donne toujours ce nom à ses documents, sans demander de format. Il reçoit donc un DOCX, [comme avec Word](compatibility-matrix.md#enregistrement).
- **Impression refusée ce jour-là** : l'adaptateur COM n'imprimait pas encore. « Impression » cochée, comme au départ, Teamworks enregistrait le premier document, affichait « Erreur : Impossible d'imprimer le document » et s'arrêtait là. Le journal de l'adaptateur COM a noté `PrintOut` avec « rien n'a été imprimé », et les files d'attente des imprimantes étaient vides avant et après.
- **Aperçu vide** : si « Aperçu avant impression sous WORD » est cochée, Teamworks attend un clic sur « Continuer » après chaque document, sauf le dernier, pour laisser le temps de le lire dans Word. Aucune fenêtre ne s'affiche, mais les trois fiches vont au bout avec chaque moteur (essai du 29 décembre). La veille, Teamworks se bloquait : `Application.Activate` manquait encore à l'adaptateur COM.
- **Modèles à préparer ailleurs** : « créer un document » échoue, car Teamworks passe par [`EnsureDispatch`](compatibility-matrix.md#appels-de-lapplication-cliente). « Modifier le document » ouvre bien le modèle, mais dans aucune fenêtre.
- **Application cliente de démonstration** : inchangée, elle demande elle aussi `Word.Application`. Elle a produit trois documents conformes sur trois avec chaque moteur, PDF compris.
- **Retour arrière** : les trois clés ont été retirées après chaque essai. Le vrai Word répondait alors à son nom, et c'est lui qui a relu les documents.
- **Journaux** : ni nom, ni valeur, ni chemin.
- **Version essayée** : celle du commit `841e92b`. Le second passage a employé l'adaptateur COM que GitHub a compilé et essayé pour ce code. Pour le premier, les deux boutons des modèles et les appels rejoués, le même code avait été compilé sur un Mac. L'aperçu du 29 décembre a été essayé avec le code qui ajoute `Application.Activate` ([PR #115](https://github.com/linagora/Office-COMutator/pull/115)), compilé lui aussi sur un Mac.
- **Teamworks n'a pas été installé par son installeur**, qui n'est pas signé et demande les droits d'administrateur. Lancé une fois, il a été arrêté à cette demande, et n'avait rien installé. Ses fichiers en ont été extraits avec `innoextract`, sans en changer aucun, puis copiés dans la VM. Un dossier `Portable`, prévu par Teamworks, lui fait garder ses données à côté de lui.
- **Ce que l'essai ne dit pas** : seuls les modèles livrés avec Teamworks ont été essayés, avec quelques fiches, sur un seul poste. Teamworks les livre aussi en `.odt`, pour OpenOffice Writer, et en partie dans le format de son propre traitement de texte : il peut donc se passer de Word sans l'adaptateur COM. Cela n'a pas été essayé.

**Moteur conseillé : ONLYOFFICE.** Les documents sont les mêmes, et il est plus rapide.

**Recommandation : Go pour remplir et enregistrer les documents de Teamworks. No-Go si l'on y prépare ses modèles.** Pour les imprimer, voir la [section suivante](#limpression).

## L'impression

**Quatre programmes écrits pour Word impriment leurs documents avec chacun des deux moteurs, et les pages obtenues sont celles du PDF.** Ce sont l'application cliente de démonstration, une macro enregistrée, un script AutoIt et Teamworks. Word ne démarre pas, et l'adaptateur COM n'ouvre aucune fenêtre. **Aucune feuille n'est encore sortie d'une vraie imprimante** : celles de l'essai écrivent dans un fichier.

Essai du 29 décembre 2026 dans la VM. Deux imprimantes ont été ajoutées pour l'essai, avec le pilote « Microsoft Print To PDF » de Windows, et l'une d'elles mise par défaut. Chacune écrit dans un fichier, sans rien demander. En pause pendant qu'un programme imprime, elle rend ensuite ses travaux un à un.

| Programme | Ce qu'il imprime | ONLYOFFICE Docs Community | Euro-Office |
|---|---|---|---|
| Application cliente de démonstration | trois documents | 3/3 | 3/3 |
| [Macro enregistrée](#une-macro-enregistrée), récrite en VBScript | un document de cinq pages, puis attend la fin. En 32 et en 64 bits | 2/2 | 2/2 |
| [Script AutoIt](#un-script-autoit) | le même document, quatre fois : en deux exemplaires, pages 2 à 3, pages 5 et 1 deux fois chacune, pages paires. En 32 et en 64 bits | 8/8 | 8/8 |
| [Teamworks](#un-logiciel-de-gestion-déquipes) | un document pour chacun de ses neuf modèles | 9/9 | 9/9 |
| Teamworks | trois fiches d'un coup | 3/3 | 3/3 |
| Teamworks | trois exemplaires d'un document | 3/3 | 3/3 |
| Pages imprimées | | 66 | 66 |
| Plus grand écart avec le PDF, sur 255 (limite 30) | | 25 | 28 |

- **Écart** : chaque page est divisée en carrés de 2 mm, et la couleur moyenne de chacun comparée à celle du PDF. Deux logiciels qui dessinent la même page s'écartent d'une vingtaine. Un mot déplacé, absent ou d'une autre police dépasse 30.
- **Choix de l'imprimante** : le script AutoIt choisit l'autre imprimante pour deux de ses impressions, puis remet la première. Chaque travail est arrivé dans la bonne file. Il demande aussi une imprimante qui n'existe pas : il reçoit une erreur, et rien ne s'imprime. Teamworks montre une liste d'imprimantes, mais ne donne pas ce choix à Word : tout sort sur l'imprimante par défaut.
- **Exemplaires** : Teamworks lance autant d'impressions que d'exemplaires, et chacune demande un nouveau PDF au service.
- **Comme Word** : les mêmes demandes ont été posées au vrai Word, qui imprime dans un fichier. Il rend les mêmes pages, dans le même ordre. Un [relevé](compatibility-matrix.md#impression) garde ses réponses à une centaine de demandes d'impression, et un test les rejoue à chaque intégration, sur les deux versions de Windows : notre adaptateur donne les mêmes pages, ou refuse quand une demande n'a pas été comparée.
- **Réseau** : sur les machines Windows de GitHub, une fausse imprimante de réseau reçoit les pages par le pilote que Windows donne à la plupart des vraies, « Microsoft IPP Class Driver ». Le format de chaque feuille, le recto verso, le bac et le choix de la couleur y arrivent justes.
- **Durées** : non comparées. D'autres travaux saturaient le Mac pendant l'essai.
- **Phases précédentes** : `scripts/phase3.sh` rejoué avec chaque moteur sur le code d'impression donne 3 documents conformes sur 3, PDF compris. L'essai ci-dessus a d'ailleurs réexercé les clients des phases précédentes (démonstration, macro, AutoIt) avec ce même code. La suite complète passe à chaque intégration, avec les deux moteurs.
- **Retour arrière** : à chaque essai, l'adaptateur COM a retiré ses clés de registre en sortant ; aucune ne restait. À la fin, les deux imprimantes d'essai, leurs ports et leur dossier ont été retirés, la copie de Teamworks effacée, et l'instantané pris avant l'essai supprimé, celui de l'utilisateur intact. L'imprimante par défaut a été remise sur celle d'avant ; la synchronisation d'imprimantes de Parallels la réaligne ensuite sur celle du Mac.
- **Journaux** : ni nom, ni valeur, ni chemin, ni imprimante.
- **Version essayée** : le code de la [PR #135](https://github.com/linagora/Office-COMutator/pull/135), compilé sur un Mac.
- **Ce que l'essai ne dit pas** : si une vraie imprimante accepte ces pages, et comment elle les rend. Windows ne destine pas [les fonctions employées](adr/0008-pages-dessinees-par-windows.md#conséquences) à ce genre de programme : une page doit donc sortir sur chaque modèle d'imprimante avant de s'y fier ([#125](https://github.com/linagora/Office-COMutator/issues/125)).

**Recommandation : Go pour essayer l'impression sur une vraie imprimante. No-Go pour s'y fier avant cet essai.**

## Moteur retenu

`docbuilder`, l'outil en ligne de commande livré dans les deux images. Ni serveur, ni réseau, ni navigateur. Il est fait pour exécuter un script puis s'arrêter, mais le service le garde allumé tant que le document est ouvert ([ADR 0002](adr/0002-un-moteur-allume-par-document.md)).

Écartés :

- **Document Builder officiel** (paquets PyPI et archive GitHub, versions 9.2 à 10.0.5) : il affiche « license is invalid » et ajoute « Unregistered Version » dans l'en-tête des documents, malgré son étiquette AGPL.
- **API HTTP `/docbuilder` du Document Server** : elle fonctionne, mais impose de faire tourner tout le serveur, un jeton JWT et un serveur de fichiers.
- **LibreOffice UNO** : solution de repli du PRD, inutile puisque G0 passe.

## Polices de symboles

Les polices du projet Wine 11.0 ont été comparées à celles de Windows, que Word met dans ses PDF. Les dessins ont été regardés côte à côte, leurs largeurs et leurs contours mesurés. Windows Server 2025 en x64 et Windows 11 en ARM64, sur les machines de GitHub, ont les mêmes fichiers.

| Police | Symboles chez Windows | Chez Wine | Gardés | Écartés |
|---|---|---|---|---|
| Symbol | 187 | 188 | 163 | ν et ′ (110, 162), d'une autre largeur ; la pomme (240), absente de Windows ; les morceaux de grands signes, comme les accolades (230 à 239, 243 à 254), souvent décalés |
| Wingdings | 222 | 48 | 47 | la main (71), pleine au lieu de blanche |
| Webdings | 222 | 7 | 7 | |

Les symboles gardés sont les mêmes, avec la même largeur. Leur place est la même à un vingtième de la taille du texte près, sauf pour ceux-ci :

- Webdings : les sept sont plus hauts, de 0,22 fois la taille du texte. Trois sont aussi un peu plus à gauche.
- Symbol : ⇔ ⇐ ⇒ sont plus hauts, de 0,2 fois la taille du texte, et θ plus bas d'autant. ∼ est plus haut de 0,1. Les crochets sont plus courts en bas, de 0,2.

Autres différences : les horloges de Wingdings (183 à 194) donnent la même heure avec 4 graduations au lieu de 12, et l'espace de Webdings est deux fois plus étroite. Le gras et l'italique n'ont pas été comparés.

L'ajout de ces polices ne change pas les 8 646 autres caractères essayés, dans trois polices de texte. Seuls changent les caractères privés d'Unicode, de U+F020 à U+F0FF : les moteurs les prennent désormais dans Symbol ou Wingdings. L'adaptateur moteur refuse le PDF d'un document qui a un caractère privé dans une police de texte, sauf si le site a ajouté cette police.

## Licences

- L'image officielle d'ONLYOFFICE contient 79 polices propriétaires de Microsoft et Monotype (Calibri, Arial...). Celle d'Euro-Office n'en contient pas.
- Notre image ne reprend du moteur que `docbuilder` et 188 polices, toutes avec une licence libre dans le fichier ou dans leur dossier. `ASC.ttf`, sans licence déclarée, est retirée.
- Six polices de Word sont remplacées dans le PDF par des polices libres de mêmes largeurs : Calibri par Carlito, Cambria par Caladea, Arial, Arial Narrow, Times New Roman et Courier New par la famille Liberation. Le moteur n'en reconnaît que le nom exact : « CALIBRI » devient Liberation Sans, plus large. Aptos, la police des documents neufs de Word, n'a pas d'équivalent.
- [Symbol, Wingdings et Webdings](#polices-de-symboles) viennent du projet Wine, sous LGPL 2.1 ou plus récente. L'image contient aussi leur licence et leur adresse d'origine, dans `/usr/share/fonts/wine`.
- À faire confirmer : un PDF contient les dessins qu'il emploie. Les trois fichiers de Wine le permettent (`fsType` 0), mais leur licence n'en dit rien.
- Microsoft [ne permet pas](https://learn.microsoft.com/en-us/typography/fonts/font-faq) de copier les polices de Windows sur un serveur.
- Redistribuer nos images oblige à respecter l'AGPL et les termes additionnels de chaque moteur (mentions, marques), et la LGPL des polices de Wine. Les licences des moteurs sont dans `/opt/engine`.
- **Notre image contient un moteur modifié, et elle le dit.** L'AGPL (§5) veut que chaque modification soit signalée et datée. Les termes d'ONLYOFFICE demandent aussi de le nommer comme logiciel d'origine. L'origine et nos trois modifications, avec leurs dates, sont dans `/opt/engine/MODIFICATIONS.txt` ([le fichier](../engine-adapter/MODIFICATIONS.txt)).
- À faire confirmer avant un usage commercial : ONLYOFFICE présente son « Document Builder Service » comme une fonction de l'offre payante Docs Developer. Le binaire utilisé ici vient de l'image Community, sans limitation constatée.

## Sécurité

- Cinq failles d'ONLYOFFICE Docs ont été publiées par Rapid7 et corrigées en 10.0. Euro-Office 9.3.10 corrige des points proches, mais le ticket [DocumentServer#646](https://github.com/Euro-Office/DocumentServer/issues/646), qui en demande le suivi, reste ouvert.
- Elles passent par le serveur web ou par un script `docbuilder` fourni par l'attaquant. Notre image ne contient pas ce serveur, et le script est écrit par l'adaptateur moteur : les valeurs lui arrivent en JSON, jamais comme du code (testé).
- Risque restant : un DOCX ou un `.doc` piégé lu par le moteur natif. Le conteneur tourne donc sans réseau, sans privilège et en lecture seule.

## Limites constatées

- Le moteur réécrit tout le DOCX : identifiants de styles renommés, parties ajoutées. Le fichier n'est donc pas identique au modèle. Une partie de la mise en forme se perd, et certains contenus aussi : l'adaptateur moteur refuse les modèles concernés ([listes](compatibility-matrix.md#modèles-refusés-à-louverture)).
- **Les deux moteurs ouvrent sans erreur un DOCX abîmé** et donnent un document vide ou incomplet : corps tronqué ou absent, en-tête, pied de page ou notes manquants. L'adaptateur moteur vérifie donc que chaque partie du modèle est lisible et que le texte auquel le corps renvoie est présent. Sinon, il refuse le modèle. Il refuse aussi, comme Word, une partie en double, dont les moteurs ne lisent qu'un exemplaire, et une DTD, dont ils perdent le texte des entités.
- **Les deux moteurs reconnaissent un élément XML à son préfixe**, et non à son espace de noms comme Word. Avec un autre préfixe que `w`, ils perdent sans erreur les tableaux et les en-têtes, et avec un autre que `dgm`, tout le SmartArt. Avec un autre que `v`, Euro-Office se bloque. L'adaptateur moteur refuse donc ces modèles. Aucun des documents produits ici par Word ou par les moteurs n'est concerné.
- **Les deux moteurs annoncent un enregistrement réussi quand la mémoire temporaire est pleine**, avec un fichier vide ou tronqué. L'adaptateur moteur vérifie donc aussi chaque document avant de le rendre, et répond par une erreur de panne s'il est abîmé. Ouvrir un modèle dans ces conditions échoue ou réussit entièrement (testé de 0 à 900 Ko libres).
- **`docbuilder` ne voit pas que `x2t` a été tué**, ce que Linux fait quand la mémoire manque. Il lit alors le fichier que `x2t` a laissé tronqué, et ouvre un document vide, sans erreur. Un relais placé devant `x2t` arrête `docbuilder` dans ce cas, et l'appelant reçoit une erreur de panne. Essai avec ONLYOFFICE et trop peu de mémoire : sur 60 documents, 31 pannes, 29 documents justes, aucun faux.
- **En convertissant un `.doc` en DOCX, `x2t` perd certains contenus sans erreur** : un trait d'union insécable, certains dessins, une image illisible, ou des mises en forme ajoutées par un enregistrement rapide. L'adaptateur moteur lit donc aussi l'original, et le compare au DOCX ([ADR 0007](adr/0007-modeles-doc-lus-par-le-moteur.md)).
- **Un `.doc` piégé de 10 Ko suffit à faire prendre à `x2t` toute la mémoire du conteneur.** Linux arrête alors un programme, parfois celui d'un autre document. `x2t` n'a donc droit qu'à 1,5 Go d'adresses, et ne convertit qu'un `.doc` à la fois. Avec le fichier piégé, il s'arrête en 5 à 8 s, et le modèle est refusé. Un modèle ordinaire demande moins de 0,6 Go, et un autre de 3 Mo de texte, 1,3 Go. `x2t` copie aussi une image autant de fois que le modèle la montre : avec 1 350 fois la même, un `.doc` de 0,7 Mo faisait prendre 2,7 Go au conteneur (essai avec ONLYOFFICE). L'adaptateur moteur l'arrête donc dès que ses fichiers dépassent `COMUTATOR_MAX_UNPACKED_SIZE_MB`.
- **Les deux moteurs dessinent le document tel qu'il est enregistré**, texte masqué compris, alors que Word recalcule certains champs. L'adaptateur moteur refuse donc le PDF des modèles concernés ([liste](compatibility-matrix.md#pdf)).
- **Les deux moteurs dessinent une zone de texte placée dans un groupe de dessins, mais n'en donnent pas le texte aux scripts.** C'est vrai aussi d'un groupe dans un autre, d'une zone de dessin et d'un groupe de l'ancien format VML. Un symbole absent de nos polices y sortait faux, sans erreur, alors que Word le dessine. Avant un PDF, l'adaptateur moteur recopie donc ce texte dans un document à part, qu'un second `docbuilder` lit pour le contrôler. `Ungroup` et `ToJSON`, essayés d'abord, échouent sur certains groupes ou en perdent les styles.
- Aucun des [modèles publics](#modèles-publics) n'a de texte groupé. En revanche, 57 des blocs livrés avec Word en ont, dont 32 de ses 114 numéros de page et 7 de ses 16 pages de garde. Avec chaque moteur, 43 donnent le texte de Word, et les 14 autres sont refusés pour une autre raison.
- Ce second moteur ajoute 0,3 s à un PDF avec ONLYOFFICE et 0,8 s avec Euro-Office, sur un Mac déjà chargé. Quatre seulement travaillent à la fois : sans cette limite, vingt PDF demandés ensemble dépassaient les 4 Go permis à Euro-Office. Avec elle, ils demandent 2,2 Go à ONLYOFFICE et 2,9 Go à Euro-Office.
- **Les deux moteurs perdent des symboles dans un SmartArt, un graphique ou une formule, sans erreur.** Word y trouve la police d'un symbole à plusieurs endroits. Les moteurs en effacent un, `a:sym`, même du DOCX, et n'écrivent pas un symbole inséré dans une formule (`w:sym`). Dans un PDF, ils dessinent un texte avec la seule police `a:latin`, et une puce avec `a:buFont`. Ils n'y suivent pas un style de liste (`a:lstStyle`), et changent un symbole en majuscules ou en petites majuscules. Ils ne donnent pas non plus ce texte aux scripts : l'adaptateur moteur le lit donc dans le XML. Il refuse le modèle si un symbole serait perdu, ou s'il vient d'un style de liste, et seulement le PDF s'il y serait mal dessiné. Un seul des modèles publics a un SmartArt, sans symbole. Aucun n'a de formule.
- **Les deux moteurs dessinent un graphique autrement que Word, sans erreur.** Ils écrivent les nombres et les dates à l'américaine, « 3.5 » ou « 5/1/2002 », même dans un document en français. Un pourcentage, un titre automatique ou le nom d'une série peut changer aussi. L'adaptateur moteur refuse donc le PDF d'un modèle qui a un graphique. Aucun des modèles publics n'en a.
- **Les deux moteurs changent certains graphiques en d'autres dans le DOCX enregistré, sans erreur.** Des bulles deviennent des points de même taille, et des secteurs de secteur un simple camembert. Des aires ou une surface en 3D perdent leur relief. Euro-Office perd aussi les étiquettes prises dans des cellules. L'adaptateur moteur refuse ces modèles.
- Les autres graphiques gardent leur classeur ou le lien vers lui. Neuf genres courants, relus dans Word, y ont le même aspect que dans le modèle : colonnes, barres, courbes, secteurs, anneau, aires, nuage, radar et colonnes en 3D. Pour les autres, seul le XML a été comparé : le genre, les valeurs et les réglages courants y sont.
- **Euro-Office ajoute un classeur vide à certains graphiques qui n'en ont pas**, et Word n'ouvre plus le document enregistré. Cela arrive si l'adresse d'une valeur manque, ou n'est pas celle d'une cellule. L'adaptateur moteur refuse donc tout graphique sans classeur. Il refuse aussi les genres récents, comme la cascade. Word n'en crée pas par COM, et n'a ouvert aucun de ceux écrits à la main pour l'essai : ils n'ont donc jamais été comparés.
- **Les moteurs perdent certaines images dans le DOCX, sans erreur, et dessinent souvent à leur place un rectangle noir.** C'est le cas d'une image seulement liée à un fichier, d'un EMZ, d'un AVIF, d'un TIFF ou d'un BMP transparent. Un TIFF peut aussi changer de couleurs ou de sens. Un WebP reste dans le DOCX, mais sort noir dans le PDF. L'adaptateur moteur refuse ces modèles. Aucun des modèles publics n'est concerné.
- Les moteurs perdent aussi une image dont le lien n'a pas les mêmes majuscules que le nom de son fichier dans l'archive. La norme (ECMA-376, partie 2) ne les distingue pas. L'adaptateur moteur refuse ces modèles.
- **Les deux moteurs prennent le code de certains symboles pour celui d'un caractère ordinaire**, même si leur police est installée. Le plus petit carré de Wingdings (160) a le code d'une espace insécable, et ↑ en Symbol (173) celui d'un trait d'union conditionnel : ils ne dessinent rien. ✓ en Wingdings a celui de « ü » : dans un texte en majuscules, ils dessinent le symbole de « Ü », ou rien. L'adaptateur moteur refuse ces PDF.
- Dans le DOCX enregistré, un symbole devient une lettre dans sa police : ✓ devient « ü » en Wingdings. Word l'affiche pourtant comme dans le modèle, même dans un texte en majuscules. Seule exception parmi les 14 formes essayées : un symbole en majuscules noté sans son préfixe habituel (`00FC` au lieu de `F0FC`) change de dessin. Aucun des [modèles publics](#modèles-publics) n'en contient.
- **Dans une case à cocher, les deux moteurs prennent ☐, ☑, ○ et ◉ en Segoe UI Symbol dans une police à eux.** L'image ne l'a pas, faute de [licence](#licences) : ils dessinent alors un autre signe, tel que « $ », sans erreur. L'adaptateur moteur écarte donc la fonction interne qui fait ce choix, et ces signes ont le même dessin qu'ailleurs dans le document. Cette fonction n'est pas documentée. Si une nouvelle version d'un moteur la change, un test échoue.
- `GetElement` ne donne pas tout le texte d'un paragraphe. Il y manque celui des cases à cocher, des listes, des dates et des contrôles de contenu placés dans un lien. L'adaptateur moteur les prend donc avec `GetAllContentControls`, pour contrôler aussi leurs symboles et leurs polices. Cette fonction donne aussi les contrôles des zones de texte et des notes du paragraphe. Ceux qui entourent des paragraphes entiers n'ont pas de `GetElementsCount`, et l'appeler arrêterait le moteur.
- **Dans un PDF des deux moteurs, chaque police TrueType annonce 256 caractères, quel que soit leur vrai nombre.** Le nombre faux est dans sa table `cmap`. Le lecteur de PDF de Windows (`Windows.Data.Pdf`) écarte alors la police et met Arial à la place. Deux autres lecteurs, poppler et PDFium, la dessinent bien. Cette table ne leur sert pas : dans chaque PDF, l'adaptateur moteur y met donc 0 caractère, sans rien changer d'autre dans la police. Avec le vrai nombre, macOS prendrait un autre caractère pour l'espace dès qu'il y en a plus de 32, et ne séparerait plus les mots d'un texte copié. La somme de contrôle de la police devient fausse, ce dont ni Windows, ni poppler, ni macOS ne tiennent compte. Un PDF déjà juste n'est pas modifié. Quand l'adaptateur moteur ne sait pas corriger une police, il rend le PDF du moteur tel quel, et le note [au journal](../README.md#lire-le-journal). La correction du moteur est [proposée à Euro-Office](https://github.com/Euro-Office/core/pull/697), et le défaut est [signalé à ONLYOFFICE](https://github.com/ONLYOFFICE/DocumentServer/issues/4046).
- D'après ses premiers octets, le PDF d'ONLYOFFICE est au format 2.0, et celui d'Euro-Office au format 1.7, comme celui de Word.
- **Les deux moteurs recopient toujours dans le PDF le titre, l'auteur, le sujet et les mots-clés du document**, ce que Word ne fait à l'export qu'avec `IncludeDocProps=True`. Sans lui, l'adaptateur moteur les vide donc le temps de l'export, puis les rétablit.
- `SearchAndReplace` remplace dans tout le document, en-têtes, pieds de page, notes et zones de texte compris, alors que `Document.Content.Find` de Word s'arrête au corps. L'adaptateur moteur ajoute donc d'abord un marqueur à chaque repère du corps, puis ne remplace que les repères marqués.
- `SearchAndReplace` laisse supprimée la valeur mise à la place d'un repère supprimé en suivi des modifications. Dans une révision, le marqueur est donc saisi à la place du repère par `EnterText`, qui sort de la révision. Ailleurs, il est ajouté par `AddText`, car `EnterText` altère les apostrophes, les espaces et la mise en forme.
- `SearchAndReplace` interprète certains codes : `^p` dans une valeur disparaît sans erreur et `^^` devient `^`. Un retour chariot disparaît aussi. Le proxy traduit donc lui-même les codes de Word, et l'adaptateur moteur crée les paragraphes.
- `InsertParagraphBreak` agit comme la touche Entrée : au bout d'un titre, le paragraphe suivant perd son style. L'adaptateur moteur garde donc un marqueur de chaque côté du curseur.
- Chaque plage de texte créée par le script ralentit toutes les modifications qui suivent. Avec une plage par nouveau paragraphe, une valeur de 255 paragraphes placée à trois endroits dépassait 20 s. Avec une plage par occurrence, elle prend 0,3 s avec les deux moteurs.
- Un remplacement ralentit donc vite avec le nombre d'occurrences. Avec ONLYOFFICE, 400 prennent 5 s et 800 prennent 33 s ; 1 000 dépassent les 60 s de `COMUTATOR_MAX_OPERATION_SECONDS`. Avec Euro-Office, 400 prennent 3 s, 800 prennent 16 s et 1 200 prennent 48 s ; 1 600 dépassent les 60 s. L'appelant reçoit alors une erreur, et le document est fermé.
- `SearchAndReplace` renvoie toujours `true`. L'adaptateur moteur compte donc les occurrences dans le texte du corps, et vérifie après coup que seules elles ont changé. Sinon, le document est fermé et l'appelant reçoit une erreur de panne.
- Les deux moteurs ne lisent pas le texte tout à fait de la même façon. `GetText` d'Euro-Office coupe à 16 bits le code des emojis, et son `Search` échoue si le texte cherché se trouve dans une formule, après une formule dans le même paragraphe, ou dans un lien qui contient un signet. Après une formule, ONLYOFFICE écrit la valeur quelques caractères à côté. L'adaptateur moteur refuse donc un repère placé après une formule. Il ne voit pas une formule placée dans un lien. Avec ONLYOFFICE, le remplacement donne alors une erreur de panne et le document est fermé.
- **Les deux moteurs changent sans erreur le code de la plupart des champs simples** (`w:fldSimple`) : `AUTHOR`, `TITLE` ou `IF` devient `REF`. Word y met une erreur à la mise à jour suivante. L'adaptateur moteur change donc ces champs, avant l'ouverture, en champs composés, que les moteurs gardent intacts. Word fait de même quand il enregistre.
- **Les deux moteurs ne lisent le contour d'un dessin VML (`wrapcoords`) que si des virgules séparent ses nombres.** Word y met des espaces. Avec un habillage « rapproché » ou « au travers », le dessin cachait donc le début des lignes dans le PDF, sans erreur, et l'habillage devenait carré dans le DOCX enregistré. L'adaptateur moteur met des virgules avant l'ouverture. Essai avec dix-huit DOCX que Word a tirés de modèles `.doc` d'une application réelle : dix avaient de 3 à 12 mots à plus de 20 points de leur place dans Word, et n'en ont plus aucun. Aucun des [modèles publics](#modèles-publics) n'a un tel contour.
- **Les deux moteurs abîment les données XML placées à côté du texte**, comme celles que SharePoint ajoute. Un élément au nom accentué leur fait perdre toute la suite, sans erreur ou avec un DOCX illisible. L'identifiant de ces données perd ses accolades. L'adaptateur moteur ne leur donne donc que des numéros, et remet les données du modèle dans le DOCX enregistré.
- **Les deux moteurs ne lisent que 256 éléments XML imbriqués.** Ils perdent sans erreur l'élément suivant, et tout ce qui vient après lui dans le corps ou le pied de page. L'adaptateur moteur refuse donc ces modèles. Le plus imbriqué des modèles publics en a 25.
- Pour connaître les polices d'un paragraphe (`GetFontNames`), Euro-Office échoue si le paragraphe contient un signet, comme un titre cité dans un sommaire. Aucun des deux moteurs ne donne celle du numéro. L'adaptateur moteur la cherche donc là où le moteur la prend : dans la liste, sinon dans la marque de paragraphe, sinon dans le style.
- Les deux moteurs échouent à décrire (`ToJSON`) un texte placé juste après un champ, ou un contrôle de contenu qui contient un champ dans le même paragraphe. L'adaptateur moteur ne peut alors contrôler ni les révisions, ni la sorte de contrôle : il refuse un repère à ces endroits.
- `CreateFile` échoue avec Euro-Office ([DocumentServer#709](https://github.com/Euro-Office/DocumentServer/issues/709)). `OpenFile` suffit à notre usage.

## Environnement relevé

| Élément | Version |
|---|---|
| Hôte | macOS 27.2.1 arm64, Parallels 27.1.0 Pro |
| Docker | Desktop 4.102.0, Engine 29.10.1, Compose 5.8.1 |
| VM | Windows 11 26H2 ARM64 (26300.9974), mis à jour en 26300.10253 le 24 décembre 2026 |
| Word | 16.0.20625.20142, x64, `Word.Application` enregistré par Office. Mis à jour en 16.0.20625.20254 le 24 décembre 2026, avec les mêmes réponses |
| Python et pywin32 | 3.13.17 x64 et 312, installés après un snapshot |
| .NET Framework | 4.8 (4.8.10008), compilateur `csc.exe` compris, déjà présent dans Windows |
