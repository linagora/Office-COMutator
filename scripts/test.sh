#!/usr/bin/env bash
# Teste les contrôles qui jugent les documents, les appels, les erreurs et les scripts, puis le service par l'API du
# proxy.
# Usage : scripts/test.sh onlyoffice|euro-office
set -euo pipefail
cd "$(dirname "$0")/.."
python3 -B tests/test_check_documents.py
python3 -B tests/test_client_calls.py
python3 -B tests/test_compare_errors.py
python3 -B tests/test_missing_members.py
source scripts/start-service.sh test "${1:?Usage : scripts/test.sh onlyoffice|euro-office}"
python3 -B tests/test_api.py
