# Démarre avec docker compose, comme chez un utilisateur, une installation séparée du service, supprimée à la fin
# du script appelant. Usage, depuis la racine du dépôt : source scripts/start-service.sh NOM onlyoffice|euro-office

export COMUTATOR_ENGINE="$2"
# Sans ce chemin, docker compose peut remonter jusqu'au projet d'un dossier parent.
export COMPOSE_FILE="$PWD/compose.yaml"
# Sur un port libre et sans le fichier .env : elle ne touche pas au service en place.
export COMPOSE_PROJECT_NAME="office-comutator-$1-$2" COMPOSE_DISABLE_ENV_FILE=1 COMUTATOR_PORT=0
unset COMUTATOR_ADDRESS
COMUTATOR_TOKEN="$(python3 -c 'import secrets; print(secrets.token_hex(32))')"
export COMUTATOR_TOKEN

trap 'docker compose --progress quiet down --volumes --remove-orphans' EXIT
# Selon sa version, `up --wait` ne montre pas les journaux d'un démarrage raté.
docker compose --progress quiet up --build --detach --wait || {
  docker compose logs >&2
  exit 1
}
