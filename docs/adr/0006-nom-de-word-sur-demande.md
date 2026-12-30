# L'adaptateur COM prend aussi le nom de Word, sur demande

Une application dont on ne peut changer ni le code, ni les réglages, demande `Word.Application` et rien d'autre. Une commande à part inscrit donc l'adaptateur COM sous ce nom aussi, pour le compte qui la lance. Tous les programmes de ce compte qui demandent Word par son nom reçoivent alors l'adaptateur COM, même ceux qui ont besoin du vrai Word : c'est à la personne qui installe de le décider. Sans cette commande, l'adaptateur COM ne porte que son nom à lui, `Comutator.Application`.

## Options écartées

- **Seulement un nom propre**, comme le voulait l'[ADR 0004](0004-nom-propre-a-l-adaptateur-com.md) : une application au code figé ne pourrait pas employer l'adaptateur COM, ce qui était le but de départ.
- **Le nom de Word à chaque inscription** : elle détournerait par surprise un poste où Word sert encore, et on ne pourrait plus comparer l'adaptateur COM à Word sur le même poste.
- **Le nom de Word pour tous les comptes du poste** : il faudrait remplacer une clé posée par Office, puis savoir la rétablir.

## Conséquences

- L'inscription ne change aucune clé d'Office. Elle est refusée si le compte a déjà une clé au nom de Word, et le retrait n'efface cette clé que si elle désigne l'adaptateur COM. Le vrai Word répond alors de nouveau.
- Retirer l'adaptateur COM retire aussi ce nom. Sinon, il ne mènerait plus à rien, et Word ne répondrait plus à ce compte.
- Les comparaisons demandent Word par son nom. Elles refusent donc de démarrer tant que l'adaptateur COM le porte : il serait comparé à lui-même.
- Les identifiants d'interface restent neufs. Une application compilée avec la bibliothèque de types de Word reçoit une erreur nette, au lieu d'appeler une fonction qui n'existe pas.
- Les erreurs gardent pour source « Microsoft Word », car une application cliente peut lire cette source pour les reconnaître.
- L'ADR 0004 relevait aussi que le droit de prendre ce nom n'avait pas été vérifié. Le projet a choisi de le prendre le 26 décembre 2026, ce doute connu.

## Mise à jour (30 décembre 2026)

Le nom propre de l'adaptateur COM était `PocWord.Application` jusqu'à la 0.1.0. Il devient `Comutator.Application` avant la première version publique : « Poc » veut dire « essai », et ce nom entre dans le code des applications clientes, où le changer plus tard les casserait. Voir la spec de la version à installer (#137). Le nom de Word, pris sur demande, n'est pas touché.
