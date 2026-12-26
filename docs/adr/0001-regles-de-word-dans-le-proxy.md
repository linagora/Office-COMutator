# Les règles de Word vivent dans le proxy, les fichiers restent sur le poste

L'adaptateur COM se contente de traduire les appels en HTTP et de lire ou d'écrire les fichiers du poste. Le proxy applique les règles de Word (portée du remplacement, codes `^`, limites, codes d'erreur) et ne reçoit ni chemin ni nom de fichier, sauf l'extension d'un modèle. Ces règles se testent donc sans Windows et se corrigent sans repasser sur chaque poste, et un nom de patient placé dans un nom de fichier ne quitte pas le poste.

## Options écartées

- **Règles dans l'adaptateur COM** : chaque correction devrait être déployée sur tous les postes.
- **Dossier partagé entre le poste et le proxy** : ne convient pas à un proxy centralisé, et expose les noms de fichiers.

## Conséquences

- Le contenu de chaque document traverse le réseau à l'ouverture et à l'enregistrement.
- Le proxy ne lit pas les documents ([ADR 0003](0003-moteur-sans-reseau.md)). C'est donc l'adaptateur moteur, seul à les lire, qui refuse un modèle ou un repère que le moteur ne rendrait pas comme Word.
- Le proxy ne sait pas non plus où se trouve la sélection. C'est donc l'adaptateur moteur qui la retient, et qui cherche à partir d'elle comme Word.
- Le proxy ne connaît pas les objets que l'application cliente garde entre deux appels, comme un `Find`. C'est donc l'adaptateur COM qui retient leurs propriétés, et les envoie à chaque appel.
- Le proxy reçoit le contenu d'un modèle, son extension et le nom de la méthode, `Documents.Open` ou `Documents.Add`, mais pas les autres arguments. C'est donc l'adaptateur COM qui refuse ceux qui n'ont jamais été comparés à Word.
- Le proxy ne voit ni les appels mal formés, ni les propriétés sans effet sur le document, ni les noms de fichiers. C'est donc l'adaptateur COM qui répond alors comme Word, erreurs comprises.
