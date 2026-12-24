# Démarre le service pour la VM Parallels, comme scripts/start-service.sh. Vide le dossier de l'essai, $output, et y met
# les réglages de l'adaptateur COM.
# Usage, depuis la racine du dépôt : source scripts/start-service-for-vm.sh NOM onlyoffice|euro-office

# L'adresse du Mac dans le réseau de Parallels : le service ne s'ouvre pas au réseau local.
address="$(prlsrvctl net info Shared | awk '/IPv4 address/ { print $3; exit }')"
source scripts/start-service.sh "$1" "$2" "${address:?Réseau partagé de Parallels introuvable}"

output="artifacts/$1/$COMUTATOR_ENGINE"
mkdir -p "$output"
rm -f "$output"/*
# Par un fichier : dans une commande, tous les programmes du poste verraient le jeton.
(
  umask 077
  printf 'COMUTATOR_URL=http://%s\nCOMUTATOR_TOKEN=%s\n' "$(docker compose port proxy 8080)" "$COMUTATOR_TOKEN" \
    > "$output/adapter.env"
)
