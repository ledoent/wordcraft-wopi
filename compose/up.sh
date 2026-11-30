#!/usr/bin/env bash
# Start the test stack with one office backend and configure Nextcloud for it.
#   bash compose/up.sh collabora|wordcraft
set -euo pipefail
here=$(cd "$(dirname "$0")" && pwd)
backend=${1:-${BACKEND:-collabora}}
case "$backend" in
  collabora) export OFFICE_UPSTREAM=collabora:9980 ;;
  wordcraft)
    export OFFICE_UPSTREAM=wordcraft:9990
    mkdir -p "$here/secrets"
    # A throwaway proof key for the test stack; production mounts one from a Secret.
    [ -s "$here/secrets/proof-key.pem" ] || openssl genrsa -out "$here/secrets/proof-key.pem" 2048 2>/dev/null
    chmod 644 "$here/secrets/proof-key.pem"
    ;;
  *) echo "usage: up.sh collabora|wordcraft" >&2; exit 2 ;;
esac
compose() { docker compose -f "$here/compose.yaml" --profile "$backend" "$@"; }
# Only one backend may hold the office-backend alias.
other=$([ "$backend" = collabora ] && echo wordcraft || echo collabora)
docker compose -f "$here/compose.yaml" --profile "$other" rm -sf "$other" >/dev/null 2>&1 || true
compose up -d --build --wait --wait-timeout 600
# The office backend is ready when the browser-facing name serves discovery.
for i in $(seq 1 150); do
  if curl -fsS -H 'Host: office.localhost:8080' http://127.0.0.1:8080/hosting/discovery 2>/dev/null | grep -q '<wopi-discovery'; then break; fi
  [ "$i" = 150 ] && { echo "up: $backend never served discovery" >&2; compose logs --no-color --tail 200 "$backend" >&2; exit 1; }
  sleep 2
done
compose exec -T nextcloud bash /opt/wordcraft-wopi/nextcloud-init.sh
echo "up: $backend at http://nextcloud.localhost:8080 (office http://office.localhost:8080)"
