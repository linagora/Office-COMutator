#!/usr/bin/env bash
# Démarre le service avec docker compose, comme chez un utilisateur, et le teste par l'API du proxy.
# Usage : scripts/test.sh onlyoffice|euro-office
set -euo pipefail
cd "$(dirname "$0")/.."

export COMUTATOR_ENGINE="${1:?Usage : scripts/test.sh onlyoffice|euro-office}"
# Sans ce chemin, docker compose peut remonter jusqu'au projet d'un dossier parent.
export COMPOSE_FILE="$PWD/compose.yaml"
# Installation séparée, sur un port libre et sans le fichier .env : elle ne touche pas au service en place.
export COMPOSE_PROJECT_NAME="office-comutator-test-$COMUTATOR_ENGINE" COMPOSE_DISABLE_ENV_FILE=1 COMUTATOR_PORT=0
unset COMUTATOR_ADDRESS
COMUTATOR_TOKEN="$(python3 -c 'import secrets; print(secrets.token_hex(32))')"
export COMUTATOR_TOKEN

trap 'docker compose --progress quiet down --volumes --remove-orphans' EXIT
docker compose --progress quiet up --build --wait
python3 -B tests/test_api.py
