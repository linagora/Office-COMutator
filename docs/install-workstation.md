# Installer l'adaptateur COM (rôle poste)

Sur chaque poste Windows, l'adaptateur COM répond à la place de Word et transmet les appels au [service](install-server.md). Cette page suffit pour l'installer.

## Ce qu'il faut

Windows 10 ou 11 à jour, dont .NET Framework 4.8 fait partie. Pour le compiler, un Windows où se trouve aussi le [SDK de .NET](https://dotnet.microsoft.com/download), version 8 ou plus récente :

```powershell
powershell -ExecutionPolicy Bypass -File com-adapter\build.ps1
```

GitHub le compile aussi, pour chaque PR et à chaque changement de `main` ([où le prendre](windows-setup.md#4-produire-les-documents-avec-ladaptateur-com)).

## Installer

Sur chaque poste, sans droits d'administration :

1. Copier le dossier `artifacts\com-adapter` à un endroit où il restera.
2. Écrire l'adresse et le jeton du service dans `%LOCALAPPDATA%\Office-COMutator\adapter.env` :

   ```bash
   COMUTATOR_URL=http://127.0.0.1:9673
   COMUTATOR_TOKEN=le même que dans le .env du service
   ```

   Pour un service sur un autre poste, mettre son adresse en `https://` (voir [chiffrer la liaison](install-server.md#chiffrer-la-liaison)).

3. Lancer `register.cmd`, dans le dossier copié. Il ajoute deux clés de registre et leurs sous-clés, pour ce compte seulement :

   ```text
   HKEY_CURRENT_USER\Software\Classes\Comutator.Application
   HKEY_CURRENT_USER\Software\Classes\CLSID\{1762140F-8029-4FD8-AB7F-DADEFFE8C068}
   ```

L'application cliente peut alors demander `Comutator.Application`, qu'elle soit en 32 ou en 64 bits. `unregister.cmd` retire ces clés. Aucune clé d'Office n'est lue ni changée.

Une application lancée par « Exécuter en tant qu'administrateur » pourrait ne pas trouver l'adaptateur COM : [d'après Microsoft](https://learn.microsoft.com/en-us/windows/win32/com/the-com-elevation-moniker), Windows ignore alors les clés du compte. Ce cas n'est pas essayé.

## Ce que l'adaptateur COM sait faire

**Il imprime sur l'imprimante par défaut de Windows, ou sur celle que choisit l'application cliente** : le document entier ou un choix de pages, en un ou plusieurs exemplaires ([détail](compatibility-matrix.md#impression)). Comme avec Word, le nom du document se lit dans la file d'attente, même depuis d'autres postes si l'imprimante est partagée. Une imprimante qui demande un nom de fichier à l'écran, comme « Microsoft Print to PDF », est refusée.

**Un nom en `.doc` donne un DOCX**, comme avec Word quand aucun format n'est demandé. Un Word d'avant 2007, ou un logiciel qui attend l'ancien format, ne lira pas ce fichier.

**Un `.doc` ouvert n'est jamais remplacé.** Si aucun format n'est demandé, Word garde l'ancien, que le service n'écrit pas. L'application cliente doit donc donner un autre nom et demander un DOCX ou un PDF ; sinon, l'enregistrement est refusé ([détail](compatibility-matrix.md#doc-ouvert)).

Les membres de Word que l'adaptateur COM connaît sont dans la [matrice de compatibilité](compatibility-matrix.md). Son journal est sur le poste, `%LOCALAPPDATA%\Office-COMutator\adapter.log` ([détail](../README.md#lire-le-journal)).

## Répondre au nom de Word

Une application qu'on ne peut pas modifier demande `Word.Application`. Pour qu'elle reçoive l'adaptateur COM, une fois celui-ci inscrit, lancer aussi `register-as-word.cmd`, dans le même dossier. Cette commande ajoute une clé de plus, pour ce compte seulement :

```text
HKEY_CURRENT_USER\Software\Classes\Word.Application
```

**Tous les programmes de ce compte qui demandent Word par son nom reçoivent alors l'adaptateur COM**, même ceux qui ont encore besoin du vrai Word. C'est pourquoi la commande est [à part](adr/0006-nom-de-word-sur-demande.md). Elle refuse d'ajouter la clé si l'adaptateur COM n'est pas inscrit pour ce compte, ou si le compte a déjà une clé à ce nom.

Pour revenir en arrière, lancer `unregister-as-word.cmd` : le vrai Word répond de nouveau. `unregister.cmd` retire aussi ce nom. Aucune des deux commandes ne touche à cette clé si elle mène à un autre programme.

Une application lancée par « Exécuter en tant qu'administrateur » pourrait quand même recevoir le vrai Word, pour la raison dite plus haut.

## Régler Teamworks

[Teamworks](https://www.teamworks.ovh), un logiciel libre de gestion d'équipes, remplit et enregistre ses modèles avec l'adaptateur COM, sans que rien n'y change ([essai](findings.md#un-logiciel-de-gestion-déquipes)). Il faut pour cela inscrire l'adaptateur COM [sous le nom de Word](#répondre-au-nom-de-word). Puis, dans l'assistant de publipostage :

- **étape 2** : choisir « Microsoft WORD » ;
- **étape 4** : **décocher « Impression »**, cochée au départ. L'adaptateur COM sait imprimer, mais cela n'a pas encore été essayé avec Teamworks ;
- **étape 4** : laisser « Aperçu avant impression sous WORD » décochée. Cochée, elle n'affiche aucun aperçu, et Teamworks attend un clic sur « Continuer » après chaque document, sauf le dernier.

Teamworks retient ces choix pour chaque catégorie de fiches : individus, contrats, candidats et candidatures. Pour imprimer un document, l'ouvrir ensuite dans un traitement de texte.

À l'étape 3, deux boutons de la liste des modèles ne marchent pas : « créer un document » et « modifier le document ». Préparer les modèles sur un poste qui a Word, puis les importer dans Teamworks.
