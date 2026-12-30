# Préparer la VM Windows

Pour produire la référence avec Word (phase 1), puis les mêmes documents avec l'adaptateur COM (phases 3 et 4), et pour [rejouer les appels de Teamworks](#6-rejouer-les-appels-de-teamworks). Office n'est pas modifié. Seuls les essais de l'adaptateur COM ajoutent des clés de registre, et ils les retirent à la fin.

Il faut une VM Parallels avec Windows 11 et Word pour Windows, et le dossier personnel du Mac partagé avec la VM (`\\Mac\Home`). Le nom de la VM est ici `Windows 11`.

Les scripts y lancent leurs commandes avec `prlctl exec`, qui échoue parfois avec `Invalid argument` quand le Mac est très chargé. Relancer alors le script.

## 1. Prendre un snapshot

Depuis le Mac, avant toute installation :

```bash
prlctl snapshot "Windows 11" --name "Avant Office-COMutator"
```

## 2. Installer Python et pywin32

Dans la VM, avec PowerShell. Tout s'installe dans le profil de l'utilisateur. Adapter le chemin du dépôt.

```powershell
winget install --id Python.Python.3.13 --architecture x64 --scope user --source winget
$venv = "$env:LOCALAPPDATA\Office-COMutator\venv"
& "$env:LOCALAPPDATA\Programs\Python\Python313\python.exe" -m venv $venv
& "$venv\Scripts\python.exe" -m pip install --no-deps --require-hashes -r '\\Mac\Home\work\Office-COMutator\client\requirements.txt'
```

pywin32 est la seule dépendance, imposée par l'application cliente de test. Sa version et ses empreintes sont fixées.

## 3. Produire la référence

Fermer Word dans la VM, puis depuis le Mac :

```bash
scripts/phase1.sh
```

Le script refuse de démarrer si Word est ouvert : pywin32 se rattache à un Word déjà ouvert, et l'application cliente finirait par le fermer. Comme celui de la phase 4, il refuse aussi si l'adaptateur COM [répond au nom de Word](../README.md#répondre-au-nom-de-word), car il serait comparé à lui-même. Ne pas ouvrir Word non plus avant la fin : le relevé ferme les fenêtres de question que Word affiche. Compter 6 à 15 minutes, ou 40 sur un Mac très chargé. Le relevé écrit aussi un instant, sous un nom tiré au hasard, dans le dossier « Documents » du compte Windows, qui peut être celui du Mac. Résultat dans `artifacts/reference/` :

| Fichier | Contenu |
|---|---|
| `serie-1/`, `serie-2/` | Deux générations des trois documents, en DOCX et en PDF ; les DOCX sont comparés entre eux |
| `serie-tracee/`, `appels-com.jsonl`, `durees.jsonl` | Troisième génération, journal des appels COM, sans chemin ni valeur, et durée de ces appels |
| `comportements.jsonl`, `limites.docx`, `suivi.docx` | Réponses de Word aux erreurs et aux cas particuliers |
| `emplacements-N.docx`, `emplacements.jsonl` | Une valeur par document, à chaque emplacement possible d'un repère |
| `ressemblances.json` | Caractères que Word trouve quand il en cherche un autre |
| `objets.jsonl` | Ce que partagent deux demandes de `Word.Application`, façons d'ouvrir et de remplir un modèle, noms relatifs |
| `reponses.jsonl` | Réponses de Word à des valeurs, des noms et des appels inattendus, sans chemin ni message |
| `reponses-applications.jsonl` | Réponses de Word aux appels d'[autres applications](compatibility-matrix.md#appels-dautres-applications), de même |

Le script en tire cinq fichiers suivis par Git. Les tests comparent le service aux deux premiers, et l'adaptateur COM aux trois autres :

- `tests/word_layout.jsonl` ;
- `tests/word_lookalikes.json` ;
- `tests/word_calls.jsonl`, les appels de l'application cliente ;
- `tests/word_answers.jsonl`, les réponses de Word aux questions de `tests/word_answers.py` ;
- `tests/application_answers.jsonl`, celles aux questions de `tests/application_answers.py`, sur ce qu'appellent d'autres applications.

S'ils changent, la réponse de Word a changé : relire la différence avant de la verser. Le compte Windows doit être en français, avec ses formats d'origine (`Set-Culture fr-FR`) : Word en tire le texte des dates et des nombres. `tests/word_answers.jsonl` commence par ces réglages.

Un sixième relevé, `tests/printing_answers.jsonl`, garde les réponses de Word sur l'impression. **Le script ne le refait pas, car Word imprime vraiment.** Pour le refaire à la main, dans Windows et sans Word ouvert, mettre d'abord par défaut une imprimante qui écrit dans un fichier, puis lancer `python tests\printing_answers.py Word.Application fixtures`.

## 4. Produire les documents avec l'adaptateur COM

Prendre un autre snapshot depuis le Mac, car cette étape touche au registre :

```bash
prlctl snapshot "Windows 11" --name "Avant PocWord"
```

Mettre l'adaptateur COM compilé dans `artifacts/com-adapter/`. Pour ne pas installer le SDK de .NET dans la VM, prendre celui que GitHub a compilé et essayé pour le même commit :

```bash
run="$(gh run list --workflow tests.yml --commit "$(git rev-parse HEAD)" --status success --limit 1 --json databaseId --jq '.[].databaseId')"
rm -rf artifacts/com-adapter
gh run download "${run:?Aucun essai réussi pour ce commit}" --name com-adapter --dir artifacts/com-adapter
```

Ne pas lancer la dernière commande sans numéro : `gh` prendrait alors le dernier programme publié, quelle que soit sa branche.

Fermer Word dans la VM, puis :

```bash
scripts/phase3.sh onlyoffice
scripts/phase3.sh euro-office
```

Chaque commande démarre un service neuf sur le Mac, qui n'écoute que dans le réseau de Parallels, et l'arrête à la fin. Dans la VM, elle :

1. ajoute deux clés de registre et leurs sous-clés, pour le compte Windows courant seulement :

   ```text
   HKEY_CURRENT_USER\Software\Classes\Comutator.Application
   HKEY_CURRENT_USER\Software\Classes\CLSID\{1762140F-8029-4FD8-AB7F-DADEFFE8C068}
   ```

2. écrit l'adresse et le jeton du service dans `%LOCALAPPDATA%\Office-COMutator\adapter.env` ;
3. lance l'application cliente de la phase 1, dont une seule ligne change : le nom de l'objet demandé ;
4. retire tout, même après un échec.

Elle échoue si :

- Word démarre ;
- l'application cliente ne fait pas les mêmes appels qu'à la phase 1 ;
- un document n'est pas conforme à la référence ;
- l'inscription ou le retrait change une autre clé, parmi celles où COM cherche les objets de ce compte (`HKEY_CURRENT_USER\Software\Classes`).

Windows change parfois d'autres clés de lui-même pendant l'essai. Elle les affiche alors, sans échouer.

Résultat dans `artifacts/phase3/`, un dossier par moteur :

| Fichier | Contenu |
|---|---|
| `*.docx`, `*.pdf` | Les documents des trois patients |
| `appels-com.jsonl`, `durees.jsonl` | Appels de l'application cliente, sans chemin ni valeur, et leur durée |
| `adapter.log`, `journal.jsonl` | [Journaux](../README.md#lire-le-journal) de l'adaptateur COM et du proxy |

Enfin, vérifier que Word répond comme avant. La première commande doit passer, et la seconde ne rien afficher :

```bash
scripts/phase1.sh
git diff --stat tests/
```

## 5. Qualifier les deux moteurs

Avec le même snapshot et le même programme compilé que pour la phase 3, et Word fermé dans la VM :

```bash
scripts/phase4.sh onlyoffice
scripts/phase4.sh euro-office
scripts/phase4.sh word
```

Avec un moteur, la commande prépare et retire tout comme à la phase 3. Entre les deux, avec le même service, elle :

1. lance l'application cliente dix fois de suite ;
2. en lance cinq à la fois, chacune avec ses patients. La cinquième n'en a qu'un et commence la première, pour quitter pendant que les autres travaillent ;
3. recommence avec une sixième, qu'elle tue en plein travail ;
4. tue l'application cliente en plein travail, et la relance aussitôt ;
5. avec `tests/replay_errors.py`, demande un modèle absent, puis produit les documents malgré des erreurs : texte introuvable dans le modèle, fichier de sortie verrouillé ;
6. avec le même programme, enregistre sans relâche, arrête le service pendant ce temps, puis redemande `Comutator.Application` ;
7. rétablit le service, et relance l'application cliente.

Une fois l'adaptateur COM retiré, Word ouvre chaque DOCX des dix séries et en tire un PDF. Avec `word`, Word fait le travail de ces dix séries, sans que rien ne touche au registre : ses durées servent à comparer. Lancer les trois commandes sur un Mac au calme, l'une après l'autre.

La commande va au bout même si un essai échoue. Elle échoue ensuite si, une seule fois :

- le texte d'un document n'est pas celui du modèle rempli pour un patient de la même application, ou une partie manque dans un DOCX ;
- Word n'ouvre pas un DOCX des séries, affiche un message en l'ouvrant, ou n'y lit pas le même texte et le même nombre de pages, de tableaux et d'images que dans la référence ;
- dans le PDF d'une série, ou dans celui que Word tire du DOCX, un mot n'est pas à la même page et à la même place que dans la référence, à 1 point près (0,35 mm) ;
- un essai échoue pour l'une des autres raisons de la phase 3 ;
- les applications lancées à la fois n'ont jamais quatre appels en cours au même moment, ou aucun document n'est ouvert quand la première quitte ;
- une application à tuer a déjà fini, ou n'a encore rien produit ;
- l'adaptateur COM ne répond pas à ces erreurs comme Word à la même question (`tests/word_answers.jsonl`), ou le fichier verrouillé a changé ;
- le service arrêté, un enregistrement laisse un fichier incomplet, ou la demande de `Comutator.Application` n'échoue pas en 30 à 60 secondes ;
- un adaptateur COM tourne encore alors que toutes les applications sont arrêtées ;
- après un essai, le service garde une session ou un document ouvert, ou ne répond plus.

Seul un Word resté ouvert l'arrête aussitôt : l'application cliente suivante s'y rattacherait.

La référence est la première série de la phase 1, dans `artifacts/reference/serie-1/`. Résultat dans `artifacts/phase4/`, un dossier par moteur et un pour Word :

| Fichier | Contenu |
|---|---|
| `releve.md` | Nombre de fichiers conformes, plus grand écart de place d'un mot, durée de chaque application et de ses étapes, mémoire du service, charge du Mac, réponses aux erreurs. Ni nom de document, ni texte |
| `serie-N/` | Les documents, les appels COM (`appels-com.jsonl`), leur durée (`durees.jsonl`), la mémoire et la charge (`mesures.json`) |
| `ensemble/`, `une-tuee/` | De même, avec un dossier par application : `1` à `4`, `breve` et `tuee`. Ceux de la dernière, tuée, sont incomplets ou manquent |
| `relance/`, `arret/` | De même, pour l'application relancée aussitôt et pour celle qui travaille au retour du service |
| `fautes/` | Les documents produits malgré les erreurs, avec un dossier par méthode qui enregistre le PDF : `SaveAs2` et `ExportAsFixedFormat` |
| `fautes/reponses.jsonl`, `arret/reponses.jsonl` | Les réponses de l'adaptateur COM à ces erreurs, et leur durée |
| `word/` | Ce que Word lit dans chaque DOCX des séries et de la référence (`lectures.jsonl`), et le PDF qu'il en tire |
| `adapter.log`, `journal.jsonl` | Journaux de l'adaptateur COM et du proxy, pour tous les essais. Après l'arrêt du service, le proxy numérote de nouveau ses sessions à partir de 1 |

À côté de ces dossiers, une image par patient montre côte à côte le PDF de Word et ceux des moteurs déjà essayés.

Les durées sont prises dans l'application cliente, autour de chaque appel COM. Elles comprennent donc tout ce qu'elle attend, avec Word comme avec un moteur.

Les objets `Application` demandés en même temps sont créés l'un après l'autre. Les applications lancées à la fois attendent donc que toutes aient le leur, puis commencent à 0,2 s d'écart. Leur ralentissement est la durée du travail qui suit, divisée par la médiane des dix séries.

## 6. Rejouer les appels de Teamworks

[Teamworks](https://github.com/Noethys/Teamworks) remplit ses modèles autrement que l'application cliente de démonstration : il cherche chaque repère avec la sélection, puis tape la valeur à sa place. `client/type_values.py`, écrit pour ce projet, fait les mêmes appels dans le même ordre, sauf l'impression. **Ne pas lancer Teamworks lui-même avec le vrai Word : il imprimerait sur l'imprimante par défaut.**

Mettre les modèles dans `artifacts/replay/modeles/`, que Git ignore. Ceux de Teamworks sont dans son dépôt, sous `teamworks/Static/Documents/`. Y ajouter `valeurs.json`, qui donne pour chaque modèle ses repères, dans l'ordre où les remplir, et leurs valeurs, **fictives** :

```json
{"Lettre.doc": {"{NOM}": "Dupont", "{ADRESSE}": "1, rue du Lac\n69000 Lyon"}}
```

Prendre le même snapshot et le même programme compilé que pour la phase 3, fermer Word dans la VM, puis :

```bash
scripts/replay-teamworks.sh word
scripts/replay-teamworks.sh onlyoffice
scripts/replay-teamworks.sh euro-office
```

La première commande produit la référence avec Word, sans que rien ne touche au registre. Les deux autres préparent et retirent tout comme à la phase 3, puis Word ouvre chaque document de l'adaptateur COM. Elles échouent si, pour un seul modèle de `valeurs.json` :

- il n'y a pas de document, ou pas de référence ;
- Word n'ouvre pas le document, ou affiche un message en l'ouvrant ;
- Word n'y lit pas le même texte et le même nombre de pages, de tableaux et d'images que dans la référence ;
- les mots du PDF que Word en tire ne sont pas ceux de la référence, dans le même ordre et aux mêmes pages.

Elles notent, sans échouer, les mots déplacés de plus de 1 point et la perte de la [ligne vide de la fin](compatibility-matrix.md#mise-en-forme-perdue-par-les-moteurs). Résultat dans `artifacts/replay/`, un dossier par moteur et un pour Word :

| Fichier | Contenu |
|---|---|
| `releve.md` | Pages, tableaux, images, mots déplacés et plus grand écart de chaque document |
| `*.doc`, `*.pdf` | Les documents, enregistrés par l'application cliente, et le PDF que Word tire de chacun |
| `lectures.jsonl` | Ce que Word lit dans chaque document |
| `appels-com.jsonl`, `durees.jsonl` | Appels de l'application cliente, sans chemin ni valeur, et leur durée |
| `adapter.log`, `journal.jsonl` | Journaux de l'adaptateur COM et du proxy |

## Retour arrière

- **Complet** : `prlctl snapshot-list "Windows 11"` donne l'identifiant, puis `prlctl snapshot-switch "Windows 11" --id <identifiant>`. Attention, tout ce qui a changé dans la VM depuis le snapshot est perdu.
- **Limité à l'adaptateur COM** : `scripts/phase3.sh`, `scripts/phase4.sh` et `scripts/replay-teamworks.sh` le retirent eux-mêmes. Après une interruption nette, ils refusent de repartir et disent ce qui reste. Le retirer alors dans la VM :

  ```bat
  reg delete "HKCU\Software\Classes\Comutator.Application" /f
  reg delete "HKCU\Software\Classes\CLSID\{1762140F-8029-4FD8-AB7F-DADEFFE8C068}" /f
  del "%LOCALAPPDATA%\Office-COMutator\adapter.*"
  ```

  Il peut aussi rester un dossier temporaire dans `%TEMP%`, sans effet. Sur le Mac, le service reste en marche, et Docker le relance à chaque démarrage. Relancer la même commande : elle le reprend, puis le supprime.

- **Limité à ce projet** : `winget uninstall --id Python.Python.3.13`, puis supprimer `%LOCALAPPDATA%\Office-COMutator`.

Le retour à un snapshot [a été essayé](findings.md#résultat-de-la-porte-g4). La désinstallation de Python ne l'a pas été.
