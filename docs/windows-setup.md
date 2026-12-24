# Préparer la VM Windows

Pour produire la référence avec Word (phase 1). Office et le registre COM ne sont pas modifiés.

Il faut une VM Parallels avec Windows 11 et Word pour Windows, et le dossier personnel du Mac partagé avec la VM (`\\Mac\Home`). Le nom de la VM est ici `Windows 11`.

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

Le script refuse de démarrer si Word est ouvert : pywin32 se rattache à une instance existante, et l'application cliente finirait par la fermer. Ne pas ouvrir Word non plus avant la fin, soit 4 à 10 minutes : le relevé ferme les fenêtres de question que Word affiche. Il écrit aussi un instant, sous un nom tiré au hasard, dans le dossier « Documents » du compte Windows, qui peut être celui du Mac. Résultat dans `artifacts/reference/` :

| Fichier | Contenu |
|---|---|
| `serie-1/`, `serie-2/` | Deux générations des trois documents, en DOCX et en PDF ; les DOCX sont comparés entre eux |
| `serie-tracee/`, `appels-com.jsonl` | Troisième génération et journal des appels COM, sans chemin ni valeur |
| `comportements.jsonl`, `limites.docx`, `suivi.docx` | Réponses de Word aux erreurs et aux cas particuliers |
| `emplacements-N.docx`, `emplacements.jsonl` | Une valeur par document, à chaque emplacement possible d'un repère |
| `ressemblances.json` | Caractères que Word trouve quand il en cherche un autre |
| `objets.jsonl` | Ce que partagent deux demandes de `Word.Application`, façons d'ouvrir un modèle, noms relatifs |
| `reponses.jsonl` | Réponses de Word à des valeurs, des noms et des appels inattendus, sans chemin ni message |

Le script en tire quatre fichiers suivis par Git. Les tests comparent le service aux deux premiers, et l'adaptateur COM aux deux autres :

- `tests/word_layout.jsonl` ;
- `tests/word_lookalikes.json` ;
- `tests/word_calls.jsonl`, les appels de l'application cliente ;
- `tests/word_answers.jsonl`, les réponses de Word aux questions de `tests/word_answers.py`.

S'ils changent, la réponse de Word a changé : relire la différence avant de la verser.

## Retour arrière

- **Complet** : `prlctl snapshot-list "Windows 11"` donne l'identifiant, puis `prlctl snapshot-switch "Windows 11" --id <identifiant>`. Attention, tout ce qui a changé dans la VM depuis le snapshot est perdu.
- **Limité à ce projet** : `winget uninstall --id Python.Python.3.13`, puis supprimer `%LOCALAPPDATA%\Office-COMutator`.

Aucune des deux procédures n'a encore été exécutée.
