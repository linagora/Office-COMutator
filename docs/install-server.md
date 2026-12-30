# Installer le service (rôle serveur)

Le service rend les documents. Il tourne dans Docker, sur le poste même ou sur un serveur que les postes joignent par le réseau. Cette page suffit pour l'installer.

## Ce qu'il faut

Docker Engine 25 ou plus récent, avec Compose. Rien d'autre : Docker télécharge le moteur et Python.

## Démarrer

Copier `.env.example` en `.env`, choisir le moteur et créer un jeton :

```bash
cp .env.example .env
# puis, dans .env : COMUTATOR_ENGINE=onlyoffice ou euro-office, et un jeton
# COMUTATOR_TOKEN=$(openssl rand -hex 32)
chmod 600 .env
```

Puis démarrer :

```bash
docker compose up --build --wait
```

La première fois, Docker télécharge le moteur choisi et Python (`docker.io`, et `ghcr.io` pour Euro-Office), puis trois polices (`raw.githubusercontent.com`).

La commande rend la main quand le service est prêt, sur `http://127.0.0.1:9673`. Si elle échoue sans dire pourquoi, voir `docker compose logs`. `docker compose down --volumes` arrête tout.

## Mettre à jour le service

Pour changer un réglage ou passer à une version plus récente, modifier `.env` ou les fichiers, puis relancer `docker compose up --build --wait`. **Une mise à jour ferme les documents ouverts** : Docker reconstruit et redémarre les conteneurs, le moteur rouvre à neuf et le proxy oublie les sessions. Avertir les postes avant.

## Réglages

Les réglages vont dans `.env`. Les deux premiers sont obligatoires.

| Réglage | Valeur par défaut |
|---|---|
| `COMUTATOR_ENGINE` | aucune, à choisir : `onlyoffice` ou `euro-office` |
| `COMUTATOR_TOKEN` | aucune, à créer : au moins 32 caractères, sans espace ni accent |
| `COMUTATOR_ADDRESS` | `127.0.0.1` : le service ne répond qu'à la machine elle-même |
| `COMUTATOR_PORT` | `9673` |
| `COMUTATOR_TLS` | `./tls` : le dossier où placer `cert.pem` et `key.pem` pour [chiffrer la liaison](#chiffrer-la-liaison) |
| `COMUTATOR_ALLOW_PLAINTEXT` | `no` : mettre `oui` pour ouvrir le service au réseau en clair, derrière un relais déjà chiffré |
| `COMUTATOR_FONTS` | `./fonts` : le dossier des [polices du site](#ajouter-des-polices) |
| `COMUTATOR_MAX_DOCUMENTS` | `20` documents ouverts à la fois, toutes sessions confondues |
| `COMUTATOR_MAX_SIZE_MB` | `50` Mo par modèle |
| `COMUTATOR_MAX_UNPACKED_SIZE_MB` | `500` Mo par modèle, une fois décompressé, ou converti pour un `.doc` |
| `COMUTATOR_MAX_OPERATION_SECONDS` | `60` secondes par opération, avant d'arrêter le moteur de ce document |
| `COMUTATOR_MAX_SILENCE_SECONDS` | `600` secondes sans demande avant de supprimer une session. Au moins `120` avec l'adaptateur COM, qui donne signe de vie chaque minute |
| `COMUTATOR_ENGINE_MEMORY` | `4g` pour le moteur, documents ouverts et fichiers temporaires compris ([mesures](findings.md#gros-documents)) |

Les réglages `COMUTATOR_MAX_…` sont des nombres entiers, de 1 à 999999.

Opérations, erreurs et exemple complet : [api.md](api.md). `GET /v1/health` dit, sans jeton, si le service est prêt. Le journal se lit avec `docker compose logs proxy` ([détail](../README.md#lire-le-journal)).

Les documents restent en mémoire vive et disparaissent à la fermeture. Si `docker info` affiche `No swap limit support`, Docker ne peut pas empêcher la machine de copier cette mémoire sur le disque : y désactiver le fichier d'échange (swap).

## Ajouter des polices

Un PDF emploie les polices du moteur, toutes libres. Celles qui manquent sont au journal, sauf Arial, Arial Narrow, Calibri, Cambria, Courier New et Times New Roman, remplacées par des polices de mêmes largeurs.

Les cases ☐ et ☑, le signe ✓, les flèches et les puces courantes de Symbol, Wingdings et Webdings sont dessinés dans un PDF sans rien ajouter. Leurs [autres symboles](compatibility-matrix.md#symboles), comme ☒ en Wingdings, font refuser le PDF tant que la police n'est pas ajoutée.

Vérifier d'abord la licence d'une police. Microsoft [ne permet pas](https://learn.microsoft.com/en-us/typography/fonts/font-faq) de copier celles de Windows sur un serveur.

Pour ajouter des polices, déposer leurs fichiers (`.ttf`, `.otf` ou `.ttc`), lisibles par tous les comptes, dans `fonts/`, que Git ignore. Un changement dans ce dossier ne compte qu'après un redémarrage du moteur, qui ferme les documents ouverts. La seconde commande attend qu'il soit prêt :

```bash
docker compose restart engine
docker compose up --wait
```

Le DOCX garde toujours le nom des polices du modèle.

## Chiffrer la liaison

Sur le poste même, l'adaptateur COM et le service se parlent sur `127.0.0.1`, hors de portée du réseau, sans chiffrement. Pour qu'un service serve d'autres postes, chiffrer la liaison.

Placer le certificat du service et sa clé dans le dossier `tls/` (ou le dossier réglé par `COMUTATOR_TLS`) :

- `cert.pem` : la chaîne complète du certificat, au nom par lequel les postes joignent le service ;
- `key.pem` : la clé privée.

Le service sert alors en TLS. **Sans certificat, le service refuse de démarrer dès que `COMUTATOR_ADDRESS` n'est plus `127.0.0.1`.** Un site qui a déjà son propre relais chiffré devant le service peut le lever avec `COMUTATOR_ALLOW_PLAINTEXT=oui`.

Sur chaque poste, l'adaptateur COM vérifie le certificat avec les autorités que Windows connaît ; son `COMUTATOR_URL` passe alors en `https://`. Un certificat périmé, d'une autorité inconnue ou au mauvais nom fait échouer la liaison, sans qu'aucune demande ne parte. Voir [l'ADR 0010](adr/0010-liaison-chiffree-entre-le-poste-et-le-service.md).

## Installer l'adaptateur COM sur les postes

Chaque poste Windows installe l'adaptateur COM, qui parle à ce service : voir [la page poste](install-workstation.md).
