# Office-COMutator

Faire produire des documents par un moteur libre à des logiciels Windows écrits pour piloter Word, sans rien y changer, ou seulement le nom demandé à Windows.

## Langage

Les termes à éviter le sont dans les textes. Dans le code, les identifiants sont en anglais : `template` pour modèle, `placeholder` pour repère.

### Côté Windows

**Application cliente** :
Le logiciel Windows qui croit piloter Word. On n'y change rien, ou seulement le nom qu'il demande à Windows.
_Éviter_ : client, application métier

**Adaptateur COM** :
Le composant Windows qui prend la place de Word auprès de l'application cliente.
_Éviter_ : adaptateur (seul), faux Word, shim

**Session** :
Une instance de Word telle que la voit l'application cliente, de son démarrage à sa fermeture.
_Éviter_ : instance, connexion

**Impression** :
La remise du rendu d'un document à Windows, pour une imprimante. Elle est faite quand Windows a tout reçu, et non quand le papier est sorti.
_Éviter_ : imprimer, pour un PDF

**Feuille** :
Ce qui sort de l'imprimante, dans le format et le sens de son papier. Une page, elle, a la taille que lui donne le document.
_Éviter_ : page

### Côté serveur

**Proxy** :
Le service qui applique les règles de Word et fait exécuter le travail par le moteur.
_Éviter_ : serveur, API

**Moteur** :
Le logiciel libre qui lit, modifie et écrit les documents : ONLYOFFICE ou Euro-Office.
_Éviter_ : Document Server, backend

**Adaptateur moteur** :
Le composant qui pilote le moteur pour le proxy, de la même façon pour les deux moteurs.
_Éviter_ : adaptateur (seul)

### Documents

**Modèle** :
Le document que l'application cliente ouvre pour le remplir, ou d'après lequel elle en crée un : un DOCX, un DOTX ou un `.doc`.
_Éviter_ : template, gabarit

**Ancien format** :
Celui de Word 97 à 2003, et des vrais `.doc`. Le nom ne suffit pas : un DOCX nommé en `.doc` reste un DOCX.

**Nouveau document** :
Un document créé d'après un modèle (`Documents.Add`), et non ouvert. Il n'a pas de fichier tant qu'il n'est pas enregistré.

**Repère** :
Un texte à remplacer dans un modèle, comme `{{nom}}`.
_Éviter_ : champ, balise, placeholder

**Emplacement** :
L'endroit d'un modèle où se trouve un repère : corps, lien, champ, note… Ce que Word fait d'une valeur en dépend.

**Sélection** :
L'endroit d'un document où se tient l'application cliente : le texte qu'elle vient de trouver, ou le point où elle écrira.
_Éviter_ : curseur, point d'insertion

**Champ** :
Un élément que Word calcule lui-même : date, numéro de page, publipostage. Ce n'est jamais un repère.

**Rendu** :
Les pages d'un document telles que le moteur les dessine dans un PDF.
_Éviter_ : impression ; rendu, pour un fichier que le service renvoie

**Référence** :
Ce que le vrai Word produit pour la même demande, et à quoi tout résultat est comparé.
_Éviter_ : oracle, attendu
