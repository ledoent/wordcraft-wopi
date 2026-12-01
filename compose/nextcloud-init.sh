#!/usr/bin/env bash
# Configure the test Nextcloud for an office backend. Runs inside the nextcloud container:
#   docker compose exec -T nextcloud bash /opt/wordcraft-wopi/nextcloud-init.sh
# Idempotent. Mirrors ledoent/infra deployments/nextcloud-demo/configure-office.sh, with test
# hostnames, plus the users and shares the E2E suite needs.
set -euo pipefail

RICHDOCUMENTS_VERSION=12.0.2
RICHDOCUMENTS_URL="https://github.com/nextcloud-releases/richdocuments/releases/download/v${RICHDOCUMENTS_VERSION}/richdocuments-v${RICHDOCUMENTS_VERSION}.tar.gz"
RICHDOCUMENTS_SHA256=5deacee4fa1bb8eb7068e86c6dadbdaf0e44f8c79df0298a2254f562e3ed949b
PASSWORD=wordcraft-e2e-only

occ() { su -s /bin/sh www-data -c "php /var/www/html/occ $(printf '%q ' "$@")"; }

for _ in $(seq 1 120); do
  occ status --output=json 2>/dev/null | grep -q '"installed":true' && break
  sleep 2
done
occ status --output=json | grep -q '"installed":true'

# richdocuments, pinned: each release line fits exactly one Nextcloud major (12.x is NC 35 only), and
# the app store's generic endpoint has served the previous major's release before.
if [ "$(occ config:app:get richdocuments installed_version 2>/dev/null || true)" != "$RICHDOCUMENTS_VERSION" ]; then
  tmp=$(mktemp)
  curl -fsSL "$RICHDOCUMENTS_URL" -o "$tmp"
  echo "$RICHDOCUMENTS_SHA256  $tmp" | sha256sum -c -
  rm -rf /var/www/html/custom_apps/richdocuments
  tar -xzf "$tmp" -C /var/www/html/custom_apps
  chown -R www-data:www-data /var/www/html/custom_apps/richdocuments
  rm -f "$tmp"
fi
occ app:enable richdocuments
occ app:disable firstrunwizard >/dev/null 2>&1 || true
occ app:disable recommendations >/dev/null 2>&1 || true

occ config:system:set allow_local_remote_servers --type=boolean --value=true
occ config:system:set default_phone_region --value=US
occ config:app:set richdocuments wopi_url --value=http://office-backend:9980
occ config:app:set richdocuments public_wopi_url --value=http://office.localhost:8080
occ config:app:set richdocuments wopi_allowlist --value=172.31.240.0/24
# Five browsers compiling the editor at once on a CI runner don't fit richdocuments' 15 s default.
occ config:app:set richdocuments timeout --value=60
occ richdocuments:activate-config --wopi-url=http://office-backend:9980 --callback-url=http://nextcloud.localhost:8080

# Test accounts: an owner, five editors, a viewer. Passwords reach occ through the environment.
ensure_user() {
  local user=$1 name=$2
  if ! occ user:info "$user" >/dev/null 2>&1; then
    su -s /bin/sh www-data -c "OC_PASS='$PASSWORD' php /var/www/html/occ user:add --password-from-env --display-name='$name' '$user'"
  fi
}
ensure_user owner 'Olive Owner'
for i in 1 2 3 4 5; do ensure_user "editor$i" "Editor $i"; done
ensure_user viewer 'Vic Viewer'
occ group:add editors >/dev/null 2>&1 || true
for i in 1 2 3 4 5; do occ group:adduser editors "editor$i"; done

# The owner's Workshop folder: editors may change it, the viewer may read it.
api() { curl -fsS -u "owner:$PASSWORD" -H 'OCS-APIRequest: true' -H 'Host: nextcloud.localhost:8080' "$@"; }
api -X MKCOL "http://localhost/remote.php/dav/files/owner/Workshop" >/dev/null 2>&1 || true
shares=$(api "http://localhost/ocs/v2.php/apps/files_sharing/api/v1/shares?path=/Workshop&format=json")
if ! grep -q '"share_with":"editors"' <<<"$shares"; then
  api -X POST "http://localhost/ocs/v2.php/apps/files_sharing/api/v1/shares?format=json" \
    -d path=/Workshop -d shareType=1 -d shareWith=editors -d permissions=31 >/dev/null
fi
if ! grep -q '"share_with":"viewer"' <<<"$shares"; then
  api -X POST "http://localhost/ocs/v2.php/apps/files_sharing/api/v1/shares?format=json" \
    -d path=/Workshop -d shareType=0 -d shareWith=viewer -d permissions=1 >/dev/null
fi

echo "nextcloud-init: richdocuments $(occ config:app:get richdocuments installed_version), backend $(occ config:app:get richdocuments wopi_url)"
