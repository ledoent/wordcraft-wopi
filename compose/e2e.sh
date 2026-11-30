#!/usr/bin/env bash
# Run the compose suite against one backend: bring the stack up, test, keep logs on failure.
#   bash compose/e2e.sh collabora|wordcraft
set -euo pipefail
here=$(cd "$(dirname "$0")" && pwd)
backend=${1:-${BACKEND:-wordcraft}}
bash "$here/up.sh" "$backend"
status=0
BACKEND=$backend npx playwright test -c "$here/../playwright.config.ts" || status=$?
if [ "$status" -ne 0 ]; then
  mkdir -p "$here/../test-results"
  docker compose -f "$here/compose.yaml" --profile "$backend" logs --no-color > "$here/../test-results/compose-$backend.log" 2>&1 || true
fi
exit $status
