#!/usr/bin/env bash
# Passe tous les modèles d'un dossier dans le service, et dit ce qu'il en rend. Ils ne quittent pas la machine.
# Usage : scripts/try-templates.sh onlyoffice|euro-office DOSSIER
set -euo pipefail
usage="Usage : scripts/try-templates.sh onlyoffice|euro-office DOSSIER"
engine="${1:?$usage}"
templates="$(cd "${2:?$usage}" && pwd)"
cd "$(dirname "$0")/.."
source scripts/start-service.sh templates "$engine"
address="$(docker compose port proxy 8080)"
COMUTATOR_PORT="${address##*:}" PYTHONPATH=docs:tests python3 -B scripts/try_templates.py "$templates"
