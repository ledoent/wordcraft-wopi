#!/usr/bin/env bash
# The E2E suite's accounts and shared folder, in any Nextcloud: an owner, five editors and a viewer,
# with the owner's Workshop folder shared to the editors (read-write) and the viewer (read-only).
# Runs inside the Nextcloud container, as root. Idempotent.
#   PASSWORD  the accounts' password (default: the compose stack's)
#   NC_HOST   a trusted domain to send as Host when calling this Nextcloud on localhost
# The compose stack runs it from nextcloud-init.sh; a restore drill pipes it into its pod.
set -euo pipefail

PASSWORD=${PASSWORD:-wordcraft-e2e-only}
NC_HOST=${NC_HOST:-nextcloud.localhost:8080}

occ() { su -s /bin/sh www-data -c "php /var/www/html/occ $(printf '%q ' "$@")"; }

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
api() { curl -fsS -u "owner:$PASSWORD" -H 'OCS-APIRequest: true' -H "Host: $NC_HOST" "$@"; }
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
