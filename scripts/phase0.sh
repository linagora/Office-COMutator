#!/usr/bin/env bash
# Phase 0 : construit l'adaptateur, le teste, génère trois DOCX sans COM et les vérifie.
# Usage : scripts/phase0.sh onlyoffice|euro-office
set -euo pipefail
cd "$(dirname "$0")/.."

engine="${1:-}"
case "$engine" in
  onlyoffice) base="onlyoffice/documentserver:10.0.0.1@sha256:ca17889f10b11141cc6441836aebdd2835cf3e1b49681b2fd6e155c94b7850b3" ;;
  euro-office) base="ghcr.io/euro-office/documentserver:v9.3.10@sha256:cf72abbbd8a1b2ab0516eb5f5a486c826debe763e1b73cf287d332443d03e486" ;;
  *) echo "Usage : $0 onlyoffice|euro-office" >&2; exit 2 ;;
esac

image="office-comutator/engine:$engine"
out="$PWD/artifacts/phase0/$engine"
rm -rf "$out" && mkdir -p "$out"

docker build --quiet --build-arg "ENGINE_IMAGE=$base" --tag "$image" engine-adapter

# Ni réseau, ni écriture hors de /tmp et du dossier de sortie, ni privilège.
sandbox=(docker run --rm --network none --read-only --tmpfs /tmp --cap-drop ALL
  --security-opt no-new-privileges --user "$(id -u):$(id -g)" -v "$PWD/fixtures:/fixtures:ro")

"${sandbox[@]}" -v "$PWD/tests:/tests:ro" --entrypoint python3 "$image" -B /tests/test_engine.py
"${sandbox[@]}" -v "$out:/out" "$image" /fixtures/template.docx /fixtures/patients.csv /out | tee "$out/journal.jsonl"
python3 -B tests/check_documents.py "$out"
