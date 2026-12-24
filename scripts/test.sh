#!/usr/bin/env bash
# Teste le contrôle des documents, puis le service par l'API du proxy.
# Usage : scripts/test.sh onlyoffice|euro-office
set -euo pipefail
cd "$(dirname "$0")/.."
python3 -B tests/test_check_documents.py
source scripts/start-service.sh test "${1:?Usage : scripts/test.sh onlyoffice|euro-office}"
python3 -B tests/test_api.py
