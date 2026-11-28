#!/usr/bin/env bash
# API smoke tests — prefer: ./scripts/e2e-local.sh (reads index.html)
# Env: ICM_URL, ICM_TOKEN, ICM_E2E_DATA, ICM_E2E_EVENTO_ID, ICM_E2E_SKIP_WRITE=1

set -euo pipefail

ROOT="$(cd "$(dirname "$0")/.." && pwd)"
if [[ -z "${ICM_URL:-}" || -z "${ICM_TOKEN:-}" ]]; then
  # shellcheck source=e2e-config.sh
  source "${ROOT}/scripts/e2e-config.sh"
  e2e_load_local_config || true
fi

URL="${ICM_URL:?Set ICM_URL or keep index.html with URL_BASE}"
TOKEN="${ICM_TOKEN:?Set ICM_TOKEN or keep index.html with TOKEN}"
DATA="${ICM_E2E_DATA:-$(date +%Y-%m-%d)}"
SKIP_WRITE="${ICM_E2E_SKIP_WRITE:-}"

api_get() {
  local acao="$1"
  shift
  local qs="?acao=$(python3 -c "import urllib.parse,sys; print(urllib.parse.quote(sys.argv[1]))" "$acao")"
  qs+="&token=$(python3 -c "import urllib.parse,sys; print(urllib.parse.quote(sys.argv[1]))" "$TOKEN")"
  while [[ $# -gt 0 ]]; do
    local k="${1%%=*}"
    local v="${1#*=}"
    qs+="&$(python3 -c "import urllib.parse,sys; print(urllib.parse.quote(sys.argv[1])+'='+urllib.parse.quote(sys.argv[2]))" "$k" "$v")"
    shift
  done
  curl -sL --max-time 60 "${URL}${qs}"
}

echo "ICM Presença API E2E — ${DATA}"
echo "ping..."
api_get ping | python3 -c "import sys,json; d=json.load(sys.stdin); assert d.get('ok')"

echo "base..."
api_get base | python3 -c "import sys,json; d=json.load(sys.stdin); assert d.get('ok'); assert 'membros' in d"

echo "eventos..."
EV="${ICM_E2E_EVENTO_ID:-}"
if [[ -z "$EV" ]]; then
  EV=$(api_get eventos "data=${DATA}" | python3 -c "import sys,json; d=json.load(sys.stdin); ev=(d.get('eventos') or []); print(ev[0]['eventoId'] if ev else '')")
fi
if [[ -z "$EV" ]]; then
  echo "No event on ${DATA}; skip presencas/VNI (set ICM_E2E_EVENTO_ID)"
  exit 0
fi
echo "eventoId=${EV}"

echo "presencas schema..."
api_get presencas "eventoId=${EV}" | python3 -c "
import sys,json
d=json.load(sys.stdin)
assert d.get('ok')
assert 'visitantesNaoIdentificados' in d
assert 'visitantesNaoIdentificadosPorClasse' in d
"

if [[ "$SKIP_WRITE" == "1" ]]; then
  echo "skip VNI write (ICM_E2E_SKIP_WRITE=1)"
  api_get presencas "eventoId=${EV}" | python3 -c "
import sys,json
d=json.load(sys.stdin)
assert d.get('ok')
assert 'visitantesNaoIdentificadosPorClasse' in d
"
else
  echo "save VNI (GET)..."
  api_get salvarVisitantesNaoIdentificados "eventoId=${EV}" "quantidade=2" "registradoPor=E2E-Local" 'porClasse={"VR":1,"SRA":1}' | python3 -c "
import sys,json
d=json.load(sys.stdin)
assert d.get('ok')
assert d.get('visitantesNaoIdentificados')==2
"

  echo "presencas roundtrip..."
  api_get presencas "eventoId=${EV}" | python3 -c "
import sys,json
d=json.load(sys.stdin)
pc=d.get('visitantesNaoIdentificadosPorClasse') or {}
assert d.get('visitantesNaoIdentificados')==2 and pc.get('VR')==1 and pc.get('SRA')==1
"

  echo "relatorioDia..."
  api_get relatorioDia "eventoId=${EV}" | python3 -c "
import sys,json
d=json.load(sys.stdin)
assert d.get('ok')
assert d.get('visitantesNaoIdentificados')==2
"

  echo "cleanup VNI..."
  api_get salvarVisitantesNaoIdentificados "eventoId=${EV}" "quantidade=0" "registradoPor=E2E-Local" 'porClasse={}' | python3 -c "import sys,json; assert json.load(sys.stdin).get('ok')"
fi

MES="${DATA:0:7}"
api_get relatorioMes "mes=${MES}" | python3 -c "import sys,json; assert json.load(sys.stdin).get('ok')"

echo "OK — all API checks passed."