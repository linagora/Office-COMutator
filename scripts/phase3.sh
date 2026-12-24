#!/usr/bin/env bash
# Phase 3 : dans la VM Parallels, l'application cliente de la phase 1, changée d'une ligne, produit trois DOCX et trois
# PDF avec l'adaptateur COM au lieu de Word. Ils sont ensuite contrôlés comme la référence (macOS).
# Usage : scripts/phase3.sh onlyoffice|euro-office [NOM_DE_LA_VM]. Préparer d'abord la VM : docs/windows-setup.md
set -euo pipefail
cd "$(dirname "$0")/.."

source scripts/start-service-for-vm.sh phase3 "${1:?Usage : scripts/phase3.sh onlyoffice|euro-office [NOM_DE_LA_VM]}"
code=0
scripts/run-in-vm.sh "${2:-Windows 11}" phase3.py "$output" || code=$?
rm "$output/adapter.env"
# Le journal sert surtout après un échec.
docker compose logs --no-log-prefix proxy > "$output/journal.jsonl"
[ "$code" = 0 ] || exit "$code"
python3 -B tests/check_documents.py "$output" --pdf
