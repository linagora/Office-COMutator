#!/usr/bin/env bash
# Dans la VM Parallels, remplit des modèles avec les appels de Teamworks, sans rien imprimer. Word les remplit d'abord,
# puis chaque moteur, avec l'adaptateur COM au lieu de Word. Les documents d'un moteur sont ensuite comparés à ceux de
# Word (macOS).
# Usage : scripts/replay-teamworks.sh word|onlyoffice|euro-office [NOM_DE_LA_VM]
# Préparer d'abord la VM et les modèles : docs/windows-setup.md
set -euo pipefail
cd "$(dirname "$0")/.."

program="${1:?Usage : scripts/replay-teamworks.sh word|onlyoffice|euro-office [NOM_DE_LA_VM]}"
templates=artifacts/replay/modeles
reference=artifacts/replay/word
if [ ! -f "$templates/valeurs.json" ]; then
  echo "Mettre d'abord les modèles et valeurs.json dans $templates : docs/windows-setup.md" >&2
  exit 1
fi
if [ "$program" = word ]; then
  # L'ancienne référence reste là tant que la VM n'est pas prête : replay_teamworks.py l'efface.
  output="$reference"
elif [ -f "$reference/lectures.jsonl" ]; then
  source scripts/start-service-for-vm.sh replay "$program"
else
  echo "Remplir d'abord les modèles avec Word : scripts/replay-teamworks.sh word" >&2
  exit 1
fi
code=0
scripts/run-in-vm.sh "${2:-Windows 11}" replay_teamworks.py "$output" "$program" || code=$?
if [ "$program" != word ]; then
  rm "$output/adapter.env"
  # Le journal sert surtout après un échec.
  docker compose logs --no-log-prefix proxy > "$output/journal.jsonl"
fi
[ "$code" = 0 ] || exit "$code"
# Comparée à elle-même, la référence montre que Word a lu chaque document sans message.
python3 -B tests/compare_replay.py "$output" "$reference" "$templates"
