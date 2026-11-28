# Source from repo scripts — do not run directly.
# Reads URL_BASE and TOKEN from local index.html (uncommitted changes included).

_e2e_repo_root() {
  cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd
}

e2e_load_local_config() {
  local root index
  root="$(_e2e_repo_root)"
  index="${root}/index.html"
  if [[ ! -f "$index" ]]; then
    echo "e2e: index.html not found at ${index}" >&2
    return 1
  fi
  ICM_URL="$(grep -E '^\s*var URL_BASE\s*=' "$index" | sed -n 's/.*"\([^"]*\)".*/\1/p' | head -1)"
  ICM_TOKEN="$(grep -E '^\s*var TOKEN\s*=' "$index" | sed -n 's/.*"\([^"]*\)".*/\1/p' | head -1)"
  if [[ -z "$ICM_URL" || -z "$ICM_TOKEN" ]]; then
    echo "e2e: could not parse URL_BASE / TOKEN from index.html" >&2
    return 1
  fi
  export ICM_URL ICM_TOKEN
}