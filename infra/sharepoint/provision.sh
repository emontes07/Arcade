#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/../.." && pwd)"

if [[ $# -ge 1 && -n "${1:-}" ]]; then
  export SITE_URL="$1"
fi

cd "$ROOT_DIR"
node infra/sharepoint/provision.js
