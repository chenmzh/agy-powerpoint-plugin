#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"

if ! command -v node >/dev/null 2>&1; then
  echo "[PowerPoint Live] Node.js 20+ is required. Install from https://nodejs.org/"
  exit 1
fi

if [ ! -d "node_modules/ws" ]; then
  echo "[PowerPoint Live] Installing production dependencies..."
  npm install --omit=dev
fi

node scripts/cli.mjs bootstrap "$@"
exec node scripts/cli.mjs start "$@"
