#!/usr/bin/env bash
# Fabrique l'archive du service : les seules sources pour le faire tourner, sans outils de développement ni moteur.
# Docker prend les moteurs chez leurs éditeurs à la version que fixe leur empreinte.
# Usage : scripts/package.sh [archive.tar.gz]
set -euo pipefail
cd "$(dirname "$0")/.."
version=$(cat VERSION)
name="office-comutator-service-$version"
output=${1:-$name.tar.gz}

# Les seules sources du service : Compose et son .dockerignore, exemple de réglages commenté, licence, sources du
# proxy et de l'adaptateur moteur, les dossiers des polices et du certificat, et la page d'installation du serveur.
files=(
  compose.yaml
  .dockerignore
  .env.example
  VERSION
  LICENSE
  proxy/Dockerfile
  proxy/proxy.py
  engine-adapter
  fonts/.gitignore
  tls/README.md
  docs/install-server.md
)

staging=$(mktemp -d)
trap 'rm -rf "$staging"' EXIT
root="$staging/$name"
for path in "${files[@]}"; do
  mkdir -p "$root/$(dirname "$path")"
  cp -R "$path" "$root/$path"
done
tar -czf "$output" -C "$staging" "$name"
echo "$output"
