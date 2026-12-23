#!/bin/sh
# Prend la place de x2t, que docbuilder lance pour ouvrir et pour enregistrer. Si Linux tue x2t, faute de mémoire par
# exemple, docbuilder ne le voit pas : il ouvre le fichier tronqué, donc un document vide. Il est alors arrêté aussi.
/opt/engine/server/FileConverter/bin/x2t.bin "$@"
status=$?
[ "$status" -le 128 ] || kill -KILL "$PPID"
exit "$status"
