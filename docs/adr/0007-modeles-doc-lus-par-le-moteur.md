# Les modèles `.doc` sont lus par le moteur, et enregistrés en DOCX

Des applications livrent encore des modèles dans l'ancien format de Word (`.doc`, Word 97 à 2003). Les deux moteurs savent le lire, aucun ne sait l'écrire. L'adaptateur moteur fait donc convertir un tel modèle en DOCX par le convertisseur du moteur, puis le traite comme tout autre DOCX. L'application cliente reçoit un DOCX, même sous un nom en `.doc`. Word fait de même quand il crée un document d'après un modèle, puis l'enregistre sans qu'on dise de format.

## Options écartées

- **Convertir les modèles une fois avec Word** : fidèle, mais il faudrait un poste avec Word et une étape de plus pour chaque modèle.
- **LibreOffice, pour lire et écrire l'ancien format** : une dépendance de plus, et une seconde conversion à comparer à Word.
- **Refuser les `.doc`** : une application au code figé ne pourrait pas employer ses propres modèles.

## Conséquences

- La conversion peut perdre quelque chose sans le dire. L'adaptateur moteur lit donc aussi l'original, sans le moteur, et refuse le modèle si du texte, une cellule de tableau ou une image manque au DOCX. Une mise en forme perdue lui échappe : seule une comparaison avec Word la montre.
- Un petit fichier piégé peut faire prendre au convertisseur toute la mémoire du conteneur. Il ne traite donc qu'un modèle à la fois, avec une mémoire limitée.
- Une personne qui a un Word d'avant 2007, ou un logiciel qui attend l'ancien format, ne lira pas ces documents, même enregistrés sous un nom en `.doc`.
- L'ancien format demandé expressément est refusé.
- Un `.doc` ouvert puis rempli ne s'enregistre que sous un autre nom, dans un format demandé. L'adaptateur COM ne remplace jamais ce fichier : une personne pourrait ne plus pouvoir lire le sien.
