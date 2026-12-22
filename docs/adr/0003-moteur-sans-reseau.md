# Le moteur tourne dans son propre conteneur, sans réseau

Le moteur lit avec du code natif des DOCX que nous ne maîtrisons pas. Il tourne donc dans un conteneur sans aucun réseau, séparé du proxy, seul exposé et seul à connaître le jeton : un document piégé ne pourrait rien envoyer dehors. Les deux conteneurs se parlent par un socket Unix, placé dans un volume partagé en mémoire.

## Options écartées

- **Un seul conteneur** : plus simple, mais il garderait un accès réseau, puisqu'il doit publier un port.
- **Un réseau interne entre les deux** : le moteur aurait une interface réseau dont il n'a pas besoin.

## Conséquences

Les documents ouverts en même temps partagent ce conteneur : un document piégé qui prendrait le contrôle du moteur pourrait lire les autres ou fausser leur résultat. L'isolement empêche la fuite vers le réseau, pas ce mélange.
