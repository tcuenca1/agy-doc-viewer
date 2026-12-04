#!/usr/bin/env bash
set -euo pipefail

REPO_ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
PLUGIN_DIR="${HOME}/.gemini/config/plugins/agy-doc-viewer"

echo "[agy-doc-viewer] Building UI and MCP server..."
(cd "${REPO_ROOT}" && npm run build)

echo "[agy-doc-viewer] Deploying plugin bundle to ${PLUGIN_DIR}..."
rm -rf "${PLUGIN_DIR}"
mkdir -p "${PLUGIN_DIR}/dist/server" "${PLUGIN_DIR}/dist/ui"

cp "${REPO_ROOT}/plugin.json" "${PLUGIN_DIR}/plugin.json"
cp "${REPO_ROOT}/mcp_config.json" "${PLUGIN_DIR}/mcp_config.json"
cp -R "${REPO_ROOT}/assets" "${PLUGIN_DIR}/assets"
cp -R "${REPO_ROOT}/skills" "${PLUGIN_DIR}/skills"
cp -R "${REPO_ROOT}/rules" "${PLUGIN_DIR}/rules"
cp "${REPO_ROOT}/dist/server/index.cjs" "${PLUGIN_DIR}/dist/server/index.cjs"
cp "${REPO_ROOT}/dist/ui/index.html" "${PLUGIN_DIR}/dist/ui/index.html"

echo "[agy-doc-viewer] Installed successfully at ${PLUGIN_DIR}"
echo "Antigravity discovers new plugins automatically. If updating an already running server, refresh MCP servers from Settings."
