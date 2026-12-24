#!/usr/bin/env bash
# Phase 3 : dans la VM Parallels, l'application cliente de la phase 1, changée d'une ligne, produit trois DOCX et trois
# PDF avec l'adaptateur COM au lieu de Word. Ils sont ensuite contrôlés comme la référence (macOS).
# Usage : scripts/phase3.sh onlyoffice|euro-office [NOM_DE_LA_VM]. Préparer d'abord la VM : docs/windows-setup.md
set -euo pipefail
cd "$(dirname "$0")/.."

# L'adresse du Mac dans le réseau de Parallels : le service ne s'ouvre pas au réseau local.
address="$(prlsrvctl net info Shared | awk '/IPv4 address/ { print $3; exit }')"
source scripts/start-service.sh phase3 "${1:?Usage : scripts/phase3.sh onlyoffice|euro-office [NOM_DE_LA_VM]}" \
  "${address:?Réseau partagé de Parallels introuvable}"

output="artifacts/phase3/$COMUTATOR_ENGINE"
mkdir -p "$output"
rm -f "$output"/*
# Par un fichier : dans une commande, tous les programmes du poste verraient le jeton.
(
  umask 077
  printf 'COMUTATOR_URL=http://%s\nCOMUTATOR_TOKEN=%s\n' "$(docker compose port proxy 8080)" "$COMUTATOR_TOKEN" \
    > "$output/adapter.env"
)
code=0
scripts/run-in-vm.sh "${2:-Windows 11}" phase3.py "$output" || code=$?
rm "$output/adapter.env"
# Le journal sert surtout après un échec.
docker compose logs --no-log-prefix proxy > "$output/journal.jsonl"
[ "$code" = 0 ] || exit "$code"
python3 -B tests/check_documents.py "$output" --pdf
