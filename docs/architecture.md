# Architecture

Vocabulaire : [GLOSSARY.md](../GLOSSARY.md). Raisons des choix et options écartées : [adr/](adr/).

```mermaid
flowchart LR
  subgraph windows["Poste Windows"]
    client["Application cliente"] -- COM --> com["Adaptateur COM, un par session"]
    com --- files[("Fichiers du poste")]
    com -- "pages dessinées par Windows" --> printer["Imprimante"]
  end
  subgraph service["Service (docker compose)"]
    subgraph front["Conteneur proxy"]
      proxy["Proxy"]
    end
    subgraph back["Conteneur engine, sans réseau"]
      adapter["Adaptateur moteur"] --> docbuilder["docbuilder, un par document"]
    end
  end
  com -- "HTTP et jeton" --> proxy
  proxy -- "socket Unix" --> adapter
```

## Rôles

- **Adaptateur COM** : répond à l'application cliente comme Word, traduit les appels COM en demandes, lit et écrit les fichiers du poste, et imprime. Le service ne reçoit aucun nom de fichier, sauf l'extension du modèle, ni aucun nom d'imprimante.
- **Proxy** : vérifie le jeton, tient les sessions, applique les règles de Word aux arguments, limite la durée des opérations et écrit le journal. Il ne lit jamais un document.
- **Adaptateur moteur** : lance un moteur par document et lui donne des ordres littéraux. Seul du service à lire les documents, il refuse ceux que le moteur ne rendrait pas comme Word. Il ne connaît ni session, ni jeton.
- **Moteur** : `docbuilder`, tel que le livrent ONLYOFFICE et Euro-Office. Il lance `x2t` pour ouvrir et enregistrer. L'adaptateur moteur lance aussi `x2t` lui-même, pour [convertir un `.doc` en DOCX](adr/0007-modeles-doc-lus-par-le-moteur.md).

| Fichier | Contenu |
|---|---|
| `com-adapter/Interfaces.cs` | Objets de Word tels que l'application cliente les voit : noms, numéros, arguments |
| `com-adapter/ComObject.cs`, `ComDate.cs`, `WordError.cs` | Réception des appels COM, conversion des arguments, erreurs rendues comme Word |
| `com-adapter/WordApplication.cs`, `WordOptions.cs`, `WordDocuments.cs`, `DocumentWalk.cs` | Objets `Application`, `Options` et `Documents` ; ouverture et création des documents, et leurs arguments ; parcours des documents ouverts |
| `com-adapter/WordDocument.cs`, `WordRange.cs` | Objets `Document`, `Range`, `Selection`, `Find` et `Replacement` |
| `com-adapter/Files.cs` | Noms, lecture et écriture des fichiers |
| `com-adapter/Printing.cs`, `PrinterQueue.cs` | Impression : imprimante, ordre des exemplaires, attente et abandon ; file d'attente de l'imprimante |
| `com-adapter/Sheet.cs` | Feuille de chaque page, et place qu'elle y prend |
| `com-adapter/WindowsPages.cs` | Pages d'un PDF, que [Windows dessine](adr/0008-pages-dessinees-par-windows.md) pour l'imprimante |
| `com-adapter/Session.cs` | Opérations demandées au proxy, signe de vie |
| `com-adapter/Transport.cs`, `Json.cs` | Envoi des demandes, et renvoi après une coupure |
| `com-adapter/ClientLinks.cs` | Liens de l'application cliente avec ses objets, et fin de son processus, pour savoir quand elle disparaît |
| `com-adapter/Program.cs`, `Settings.cs`, `Journal.cs` | Démarrage et arrêt, réglages, journal |
| `proxy/proxy.py` | API, sessions, règles de Word, journal |
| `engine-adapter/engine_adapter.py` | Ordres du proxy, démarrage et arrêt des moteurs |
| `engine-adapter/document.js` | Travail dans le moteur : remplacer, chercher à partir de la sélection, écrire à sa place, relever les caractères à dessiner dans un PDF, enregistrer |
| `engine-adapter/checks.py` | Contrôle du modèle à l'ouverture, et de chaque document avant de le rendre |
| `engine-adapter/old_format.py` | Contrôle d'un `.doc`, avant puis après sa conversion en DOCX |
| `engine-adapter/preparation.py` | Récriture avant l'ouverture : champs simples, pour que les moteurs gardent leur code, et contours des dessins VML, pour qu'ils les lisent |
| `engine-adapter/fields.py` | Dates du corps et champs d'un nouveau document, que Word met à jour |
| `engine-adapter/xml_data.py` | Données XML placées à côté du texte, comme celles de SharePoint : mises de côté à l'ouverture, puis rendues intactes dans le DOCX |
| `engine-adapter/settings.py` | Mode de compatibilité du modèle |
| `engine-adapter/web_hidden.py` | Texte masqué dans le seul affichage Web, que Word ne trouve pas avec la sélection |
| `engine-adapter/parts.py` | Récriture de quelques parties d'un DOCX ; DOTX changé en DOCX |
| `engine-adapter/printing.py`, `fonts.py` | Contrôles avant un PDF : champs, texte masqué, révisions, graphiques, polices ; et, avant d'y choisir des pages à imprimer, leur numérotation |
| `engine-adapter/groups.py` | Texte des groupes de dessins, recopié à part pour ces contrôles |
| `engine-adapter/drawings.py` | Symboles et polices des SmartArt, des graphiques et des formules : relevés et contrôlés à l'ouverture, puis avant un PDF |
| `engine-adapter/pdf_fonts.py` | Correction des polices d'un PDF avant de le rendre : le lecteur de Windows les écarterait |
| `engine-adapter/x2t.sh` | Relais devant `x2t`, qui arrête `docbuilder` si `x2t` est tué |
| `compose.yaml` | Les deux conteneurs, leurs limites et leurs réglages |

## Trajet d'un remplacement

1. L'application cliente appelle `Find.Execute`. L'adaptateur COM complète les arguments omis avec les propriétés du même `Find`, puis les envoie avec le numéro d'opération suivant.
2. Le proxy vérifie le jeton, la session et le numéro, puis chaque argument. Une valeur jamais comparée à Word est refusée.
3. Il traduit la demande en ordre littéral : les caractères acceptés à chaque position, et les paragraphes à écrire. Il ne reste aucun code `^` à interpréter.
4. L'adaptateur moteur écrit l'ordre dans le dossier du document, où `docbuilder` l'attend.
5. `document.js` cherche les occurrences dans le corps. Si Word donnait un autre résultat à l'un de ces emplacements, il refuse sans rien changer. Sinon il remplace, puis relit tout le corps.
6. Le nombre d'occurrences remonte jusqu'à l'adaptateur COM. Le proxy garde la réponse, au cas où la demande serait renvoyée.

Une recherche à partir de la sélection suit le même trajet, et ne change rien au document. Elle est refusée dans les mêmes cas, mais ne juge que l'occurrence trouvée, dans son paragraphe. `document.js` retient où se trouve la sélection, et en part comme Word : de la fin du texte sélectionné si c'est lui qu'on cherche encore, ou à l'intérieur seulement si c'en est un autre. Il oublie cette place après un remplacement, qui a pu la déplacer, sauf si c'est le début du document.

Une saisie (`Selection.TypeText`) passe par le même code qu'un remplacement, mais pour le seul texte sélectionné. Elle le cherche dans son paragraphe, et non dans tout le corps : dès qu'une valeur ajoute un paragraphe, les moteurs ne donnent plus les occurrences dans l'ordre du texte.

## Trajet d'une impression

1. L'application cliente appelle `PrintOut`. Le proxy vérifie les arguments, et rend le document entier dans un PDF, avec la liste des pages à imprimer et le nombre d'exemplaires. L'adaptateur COM le garde en mémoire, sans l'écrire sur le poste.
2. L'adaptateur COM prend l'imprimante qu'a choisie l'application cliente, ou celle par défaut de Windows, et choisit la feuille de chacune de ces pages. Si l'une n'y tient pas, il refuse avant d'envoyer quoi que ce soit.
3. Le lecteur de PDF de Windows dessine les pages une à une dans la file d'attente de l'imprimante, pour chaque exemplaire. L'adaptateur COM y met le nom du document, que le service ne connaît pas : il peut se lire depuis d'autres postes si l'imprimante est partagée.
4. L'application cliente reprend la main quand Windows a tout reçu. Après une minute sans progrès, l'adaptateur COM annule le travail et rend une erreur.

## Durées de vie

- **Adaptateur COM** : un processus par objet `Application`, que Windows lance à la demande. Il s'arrête à `Quit`, ou après un appel qui trouve sa session perdue ou le service injoignable. Si l'application cliente disparaît ou lâche tous ses objets, il quitte la session à sa place, puis s'arrête.
- **Session** : jusqu'à ce que l'appelant la quitte, ou reste dix minutes sans rien demander. L'adaptateur COM donne signe de vie chaque minute : une application cliente peut donc rester inactive.
- **Document** : un processus `docbuilder` et un dossier en mémoire, jusqu'à la fermeture du document, la fin de la session, une panne ou une opération trop longue. Une panne n'emporte que son document. Si le modèle a du texte dans un groupe de dessins, un second `docbuilder` s'y ajoute le temps du contrôle qui précède un PDF. Quatre documents au plus en ont un au même moment. Un `.doc` est d'abord converti en DOCX, un seul à la fois, avec une [mémoire limitée](findings.md#limites-constatées).
- **Polices** : relevées au démarrage du moteur, puis figées.

Ce que l'appelant reçoit dans chaque cas : [api.md](api.md#coupures-et-pannes).

## Sécurité

- Seul le proxy ouvre un port, joignable par défaut depuis la machine elle-même seulement, et protégé par un jeton.
- Le service ne lit les documents que dans un conteneur sans réseau. Seul `scripts/try-templates.sh`, que l'administrateur lance lui-même, lit des modèles sur la machine.
- Les deux conteneurs tournent en lecture seule, sans privilège et avec une mémoire limitée.
- Les documents restent en mémoire vive. Le journal ne contient ni valeur, ni repère, ni identifiant, ni jeton.
- L'adaptateur COM s'installe sous un seul compte, sans droits d'administration, et n'ouvre aucun port. Le jeton est dans un fichier du profil, pas dans le registre.
- Il joint le service sans passer par le proxy web du poste et sans suivre de redirection : ni le jeton ni les documents ne partent ailleurs.

## Changer de moteur

`COMUTATOR_ENGINE` choisit l'image d'origine. Tout le reste est commun : aucune ligne de code ne dépend du moteur choisi. Les versions sont figées dans `engine-adapter/Dockerfile`. Avant d'en changer une, relancer avec ce moteur la suite de tests, `scripts/replay-teamworks.sh` et toutes les commandes `scripts/phase*.sh` qui en prennent un.
