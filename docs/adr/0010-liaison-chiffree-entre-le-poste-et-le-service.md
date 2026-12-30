# La liaison entre le poste et le service est chiffrée

Le proxy sert en TLS dès qu'un certificat et sa clé sont présents dans `/etc/comutator/tls` (`cert.pem` et `key.pem`), un dossier monté en lecture seule, que le site remplit. Sans certificat, le proxy refuse de démarrer s'il s'ouvre au réseau : il ne démarre que si `COMUTATOR_ADDRESS` désigne la machine elle-même, ou si `COMUTATOR_ALLOW_PLAINTEXT` l'autorise, pour un site qui a déjà son propre relais chiffré devant le service.

L'adaptateur COM ne change pas : il appelle une adresse `https://`, et .NET vérifie le certificat du serveur avec les autorités que Windows connaît, sans qu'aucun réglage ne coupe cette vérification. Un certificat périmé, d'une autorité inconnue ou au mauvais nom fait échouer la liaison avant qu'une seule demande ne parte.

Sur le poste lui-même, la liaison n'est pas chiffrée : l'adaptateur COM et le service par défaut se parlent sur `127.0.0.1`, que rien d'autre n'écoute.

## Options écartées

- **Chiffrer aussi la liaison sur le poste même** : elle ne sort pas de la machine, et il faudrait un certificat valable pour `127.0.0.1` sur chaque poste. Le gain ne vaut pas la gêne.
- **Un réglage qui coupe la vérification du certificat côté adaptateur COM** : il finirait par rester activé en production, et la liaison ne protégerait plus de rien.
- **Chiffrer de bout en bout jusqu'au moteur** : le moteur n'a pas de réseau et ne parle au proxy que par un socket Unix du même hôte, déjà hors de portée du réseau.
- **Exiger le certificat même sur la machine elle-même** : le premier essai sur un poste demanderait un certificat avant de pouvoir rien faire.

## Conséquences

- Le proxy lie toujours `0.0.0.0:8080` dans son conteneur ; c'est `COMUTATOR_ADDRESS`, qui règle à la fois l'exposition par `docker compose` et le contrôle du proxy, qui dit si le service s'ouvre au réseau. Les deux viennent du même réglage, donc restent d'accord.
- Le contrôle de santé du conteneur parle au proxy dans le même schéma que le réseau : en TLS quand le certificat est là, sans vérifier le nom, car il s'adresse à `127.0.0.1`.
- Un certificat ou une clé illisibles arrêtent le démarrage avec un message clair, plutôt que de servir en clair sans prévenir.
- La documentation d'installation garde `COMUTATOR_URL=http://…` pour un service sur le poste même, et `https://…` dès qu'il est ailleurs.
