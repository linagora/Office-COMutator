# Certificat du service

Pour chiffrer la liaison entre le poste et le service, placer ici :

- `cert.pem` : le certificat du service (la chaîne complète, du certificat du serveur aux autorités), au nom par lequel l'adaptateur COM joint le service ;
- `key.pem` : la clé privée du certificat.

Le proxy sert alors en TLS. **Ne pas committer ces deux fichiers** : ce dépôt les ignore (voir `.gitignore`).

Sans ces fichiers, le service répond en clair, et ne démarre que s'il ne répond qu'à la machine elle-même (`COMUTATOR_ADDRESS` reste `127.0.0.1`). Pour ouvrir le service au réseau en clair — un site qui a déjà son propre relais chiffré devant lui —, régler `COMUTATOR_ALLOW_PLAINTEXT=oui`.

Pour pointer ailleurs que ce dossier, régler `COMUTATOR_TLS` sur le chemin du dossier qui contient `cert.pem` et `key.pem`. Voir `README.md` et `docs/adr/0010-liaison-chiffree-entre-le-poste-et-le-service.md`.
