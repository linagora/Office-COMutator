#!/usr/bin/env bash
# Phase 2 : produit trois DOCX et trois PDF par l'API du proxy, puis les contrôle comme la référence (macOS).
# Usage : scripts/phase2.sh onlyoffice|euro-office
set -euo pipefail
cd "$(dirname "$0")/.."
source scripts/start-service.sh phase2 "${1:?Usage : scripts/phase2.sh onlyoffice|euro-office}"

output="artifacts/phase2/$COMUTATOR_ENGINE"
mkdir -p "$output"
rm -f "$output"/*
address="$(docker compose port proxy 8080)"
code=0
COMUTATOR_PORT="${address##*:}" python3 -B docs/example.py \
  fixtures/template.docx fixtures/patients.csv "$output" || code=$?
# Le journal sert surtout après un échec.
docker compose logs --no-log-prefix proxy > "$output/journal.jsonl"
[ "$code" = 0 ] || exit "$code"
python3 -B tests/check_documents.py "$output" --pdf
