#!/usr/bin/env bash
# Local E2E — no git commit or GitHub Pages deploy required.
#
# - Uses URL_BASE + TOKEN from your working copy of index.html
# - API tests hit the live Web App (Google Sheets backend)
# - Optional UI: ICM_E2E_UI=1 opens a local static server for manual check
#
# Usage (from anywhere):
#   ./scripts/e2e-local.sh
#   ICM_E2E_UI=1 ./scripts/e2e-local.sh
#   ICM_E2E_SKIP_WRITE=1 ./scripts/e2e-local.sh   # read-only API checks
#   ICM_E2E_DATA=2026-11-28 ICM_E2E_EVENTO_ID='...' ./scripts/e2e-local.sh

set -euo pipefail

ROOT="$(cd "$(dirname "$0")/.." && pwd)"
# shellcheck source=e2e-config.sh
source "${ROOT}/scripts/e2e-config.sh"
e2e_load_local_config

echo "Local E2E — config from ${ROOT}/index.html"
echo "URL: ${ICM_URL}"
echo "Token: ${ICM_TOKEN:0:8}..."

export ICM_E2E_DATA="${ICM_E2E_DATA:-$(date +%Y-%m-%d)}"
export ICM_E2E_EVENTO_ID="${ICM_E2E_EVENTO_ID:-}"
export ICM_E2E_SKIP_WRITE="${ICM_E2E_SKIP_WRITE:-}"

if [[ "${ICM_E2E_UI:-0}" == "1" ]]; then
  PORT="${ICM_E2E_PORT:-8765}"
  if lsof -i ":${PORT}" -sTCP:LISTEN >/dev/null 2>&1; then
    echo "UI: http://127.0.0.1:${PORT}/index.html (server already on port ${PORT})"
  else
    (cd "$ROOT" && python3 -m http.server "$PORT" >/dev/null 2>&1 &)
    echo "UI: http://127.0.0.1:${PORT}/index.html (static server started; Ctrl+C does not stop it)"
  fi
  echo "Manual: operador → evento → Visitante não identificado → Salvar → Relatório"
fi

exec "${ROOT}/scripts/e2e-api.sh"