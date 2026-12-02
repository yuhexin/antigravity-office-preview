#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
REPO_ROOT="$(cd "${SCRIPT_DIR}/.." && pwd)"
TARGET_DIR="${1:-${HOME}/.gemini/config/plugins/office-preview}"

if ! command -v node >/dev/null 2>&1; then
  echo "Error: Node.js (>= 18) is required on macOS/Linux." >&2
  exit 1
fi

echo "==> Installing Antigravity Office & Document Preview to ${TARGET_DIR}"
rm -rf "${TARGET_DIR}"
mkdir -p "${TARGET_DIR}"

for item in plugin.json mcp_config.json README.md LICENSE assets rules skills dist scripts; do
  if [ -e "${REPO_ROOT}/${item}" ]; then
    cp -R "${REPO_ROOT}/${item}" "${TARGET_DIR}/${item}"
  fi
done

chmod +x "${TARGET_DIR}/dist/server.mjs"
echo "==> Done! Open Antigravity -> Customizations -> Plugins to manage 'office-preview'."
