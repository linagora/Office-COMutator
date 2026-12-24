#!/usr/bin/env bash
# Lance dans la VM Parallels un script Python de ce dossier, avec le Python que docs/windows-setup.md y installe.
# Usage : scripts/run-in-vm.sh NOM_DE_LA_VM SCRIPT.py [CHEMIN_DANS_LE_DÉPÔT [ARGUMENTS...]]
set -euo pipefail
cd "$(dirname "$0")/.."

# La VM voit le dossier personnel du Mac sous \\Mac\Home : le dépôt doit s'y trouver.
repository="\\\\Mac\\Home${PWD#"$HOME"}"
python="%LOCALAPPDATA%/Office-COMutator/venv/Scripts/python.exe"
command="$python -X utf8 $repository/scripts/$2 ${3:+$repository/$3} ${*:4}"
prlctl exec "$1" --current-user cmd /c "${command//\//\\}"
