# Un moteur reste allumé pour chaque document ouvert

`docbuilder` est fait pour exécuter un script puis s'arrêter, alors que l'application cliente attend une réponse après chaque remplacement. On garde donc un processus par document ouvert, qui attend ses commandes : 10 ms par remplacement, contre 400 ms (ONLYOFFICE) ou 740 ms (Euro-Office) en relançant le moteur à chaque fois.

## Options écartées

- **Relancer le moteur à chaque opération** : 12 à 22 s pour 30 repères, d'après ces mesures. C'est la solution de repli.
- **Accumuler les remplacements jusqu'à l'enregistrement** : il faudrait répondre à `Find.Execute` sans le moteur, au risque de donner une autre réponse que lui.
- **Charger la bibliothèque native dans Python** : aucun gain mesuré, et des symboles internes à suivre.

## Conséquences

- Chaque document ouvert occupe 90 à 150 Mo, d'où une limite réglable.
- L'attente des commandes s'appuie sur `native.GetFileString`, une fonction non documentée : les tests doivent la couvrir à chaque changement de version d'un moteur.
- Si le processus meurt, le document est perdu et l'application cliente reçoit une erreur, comme quand Word plante.
