#!/usr/bin/env bash
# Phase 1 : produit la référence avec Word dans la VM Parallels, puis la contrôle sur le Mac.
# Usage : scripts/phase1.sh [NOM_DE_LA_VM]. Préparer d'abord la VM : docs/windows-setup.md
set -euo pipefail
cd "$(dirname "$0")/.."

scripts/run-in-vm.sh "${1:-Windows 11}" phase1.py
for serie in serie-1 serie-2 serie-tracee; do
  python3 -B tests/check_documents.py "artifacts/reference/$serie" --pdf
done
python3 -B tests/check_same.py artifacts/reference/serie-1 artifacts/reference/serie-2
# Référence versionnée, à laquelle les tests du service comparent les deux moteurs.
python3 -B tests/word_layout.py artifacts/reference
cp artifacts/reference/ressemblances.json tests/word_lookalikes.json
# Références de l'adaptateur COM : les appels de l'application cliente, et les réponses de Word.
cp artifacts/reference/appels-com.jsonl tests/word_calls.jsonl
# Sans les fins de ligne de Windows : Git verrait sinon un changement à chaque ligne.
tr -d '\r' < artifacts/reference/reponses.jsonl > tests/word_answers.jsonl
tr -d '\r' < artifacts/reference/reponses-applications.jsonl > tests/application_answers.jsonl
shasum -a 256 client/generate.py
