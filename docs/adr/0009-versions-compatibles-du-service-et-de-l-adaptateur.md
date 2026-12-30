# Le service et l'adaptateur COM refusent de travailler ensemble si leurs versions ne vont pas

L'adaptateur COM annonce sa version à l'ouverture de chaque session. Le service accepte sa propre version et la précédente, et refuse les autres avec une erreur qui donne les deux numéros. L'adaptateur COM, de son côté, refuse un service plus ancien que lui. Une mise à jour d'un poste commence donc toujours par le service.

La compatibilité se compare sur le couple majeur.mineur du numéro de version ; le correctif est ignoré. Le service accepte un adaptateur de même majeur dont le mineur est le sien ou le précédent (une marche de retard, le temps qu'un poste rattrape le service). Il refuse un mineur plus récent, un mineur plus ancien de deux marches ou plus, et un majeur différent. L'adaptateur COM refuse un service dont le couple majeur.mineur est plus petit que le sien.

Le numéro de version est le même pour les deux : celui du fichier `VERSION` du dépôt, seule source du numéro. « La précédente » se calcule à partir de ce numéro, non d'une liste des versions déjà publiées : le service n'en tient pas.

## Options écartées

- **Comparer la version entière, correctif compris** : un correctif du service obligerait à mettre à jour tous les adaptateurs du poste, alors qu'un correctif ne change pas la façon dont ils se parlent.
- **N'accepter que la version identique** : une mise à jour devrait changer le service et tous les adaptateurs au même instant, impossible sur un poste où plusieurs applications tournent.
- **Laisser le seul service juger** : un service d'une version future pourrait accepter par erreur un adaptateur trop récent. L'adaptateur qui refuse lui-même un service plus ancien que lui est une seconde barrière, utile le jour où la règle du service aura changé.
- **Deux marches de retard ou plus** : plus un adaptateur peut traîner, plus le service doit garder d'anciennes façons de répondre. Une seule marche suffit au temps d'une mise à jour.

## Conséquences

- Une mise à jour d'un poste met à jour le service d'abord, puis les adaptateurs. Dans l'autre ordre, le service refuse l'adaptateur trop récent, et l'adaptateur refuse le service trop ancien : les deux donnent une erreur nette plutôt qu'un comportement indéfini.
- Un programme qui appelle l'API du service sans passer par l'adaptateur COM n'annonce pas de version. Le service ne lui applique alors aucun contrôle : la version est un argument facultatif de l'ouverture de session.
- La réponse à l'ouverture d'une session porte la version du service, pour que l'adaptateur COM sache à qui il parle.
- L'erreur de version donne les deux numéros, celui du service et celui de l'adaptateur, pour que la personne qui installe sache lequel mettre à jour.
