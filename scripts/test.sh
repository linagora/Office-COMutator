#!/usr/bin/env bash
# Teste le service par l'API du proxy.
# Usage : scripts/test.sh onlyoffice|euro-office
set -euo pipefail
cd "$(dirname "$0")/.."
source scripts/start-service.sh test "${1:?Usage : scripts/test.sh onlyoffice|euro-office}"
python3 -B tests/test_api.py
