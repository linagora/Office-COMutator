#!/usr/bin/env bash
# Phase 4 : dans la VM Parallels, l'application cliente, changée d'une ligne, produit dix séries de documents de suite,
# puis plusieurs travaillent à la fois, avec le même service. Des erreurs relevées avec Word sont ensuite rejouées. Tous
# les documents sont contrôlés, et chaque essai est mesuré (macOS). Avec « word », Word donne les durées à comparer.
# Usage : scripts/phase4.sh onlyoffice|euro-office|word [NOM_DE_LA_VM]. Préparer d'abord la VM : docs/windows-setup.md
set -euo pipefail
cd "$(dirname "$0")/.."

program="${1:?Usage : scripts/phase4.sh onlyoffice|euro-office|word [NOM_DE_LA_VM]}"
if [ ! -d artifacts/reference/serie-1 ]; then
  echo "Produire d'abord la référence avec Word : scripts/phase1.sh" >&2
  exit 1
fi
if [ "$program" = word ]; then
  output=artifacts/phase4/word
  rm -rf "$output"
  mkdir -p "$output"
else
  source scripts/start-service-for-vm.sh phase4 "$program"
fi
code=0
PYTHONPATH=tests python3 -B scripts/qualify.py "$output" "$program" 10 "${2:-Windows 11}" || code=$?
if [ "$program" != word ]; then
  rm "$output/adapter.env"
  # Le journal sert surtout après un échec. Celui d'avant l'arrêt du service y est déjà.
  docker compose logs --no-log-prefix proxy >> "$output/journal.jsonl"
fi
exit "$code"
