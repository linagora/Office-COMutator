# L'adaptateur COM porte son propre nom, pas celui de Word

**Remplacé par l'[ADR 0006](0006-nom-de-word-sur-demande.md)** : l'adaptateur COM peut aussi prendre le nom de Word.

L'adaptateur COM s'inscrit sous le nom `Comutator.Application`, jamais sous `Word.Application`. Une application cliente change donc une ligne, le nom qu'elle demande, et rien d'autre. Reprendre le nom de Word détournerait aussi les logiciels du compte qui ont besoin du vrai Word, et le droit de le faire n'a pas été vérifié.

## Options écartées

- **Prendre le nom de Word** : l'application cliente resterait intacte, ce qui était le but de départ.
- **Un lanceur qui change le nom au moment de la demande** : il faudrait démarrer chaque application par lui, et rien dans son code ne montrerait le changement.

## Conséquences

- Une application dont on ne peut changer ni le code, ni le nom demandé, ne peut pas employer l'adaptateur COM.
- Word reste utilisable à côté : l'inscription ajoute deux clés de registre et leurs sous-clés, et ne lit ni ne change aucune clé d'Office.
- Le nom de Word n'apparaît qu'à un endroit : les erreurs ont pour source « Microsoft Word », car une application cliente peut lire cette source pour les reconnaître.
- Les identifiants d'interface sont neufs eux aussi. Une application compilée avec la bibliothèque de types de Word reçoit ainsi une erreur nette, au lieu d'appeler une fonction qui n'existe pas.
- La porte G3 compare à la référence un script changé d'une seule ligne.
