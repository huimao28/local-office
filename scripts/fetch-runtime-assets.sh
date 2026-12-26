#!/usr/bin/env bash
set -euo pipefail

DS_VERSION="${DS_VERSION:-9.3.1}"
X2T_RELEASE="${X2T_RELEASE:-v9.3.2%2B4}"
ROOT_DIR="$(cd "$(dirname "$0")/.." && pwd)"
OO_DIR="${ROOT_DIR}/public/vendor/onlyoffice"
X2T_DIR="${ROOT_DIR}/public/vendor/x2t"

echo "==> Fetching x2t-wasm (${X2T_RELEASE}) into ${X2T_DIR}"
mkdir -p "${X2T_DIR}"
curl -fSL "https://github.com/cryptpad/onlyoffice-x2t-wasm/releases/download/${X2T_RELEASE}/x2t.zip" -o /tmp/local-office-x2t.zip
unzip -qo /tmp/local-office-x2t.zip -d "${X2T_DIR}"
rm -f /tmp/local-office-x2t.zip

if command -v docker >/dev/null 2>&1; then
  echo "==> Extracting ONLYOFFICE ${DS_VERSION} static assets via Docker into ${OO_DIR}"
  mkdir -p "${OO_DIR}"
  CID=$(docker create "onlyoffice/documentserver:${DS_VERSION}")
  trap 'docker rm -f "${CID}" >/dev/null 2>&1 || true' EXIT
  docker cp "${CID}:/var/www/onlyoffice/documentserver/fonts" "${OO_DIR}/fonts"
  docker cp "${CID}:/var/www/onlyoffice/documentserver/sdkjs" "${OO_DIR}/sdkjs"
  docker cp "${CID}:/var/www/onlyoffice/documentserver/web-apps" "${OO_DIR}/web-apps"
  docker cp "${CID}:/var/www/onlyoffice/documentserver/sdkjs-plugins" "${OO_DIR}/sdkjs-plugins"
  cp "${OO_DIR}/web-apps/apps/api/documents/api.js.tpl" "${OO_DIR}/web-apps/apps/api/documents/api.js"
  cp "${ROOT_DIR}/onlyoffice-skin/themes/"*.json "${OO_DIR}/web-apps/apps/common/main/resources/themes/"
  echo "==> Done! Run 'pnpm dev' to launch full ONLYOFFICE + x2t-wasm locally."
else
  echo "WARNING: Docker not found. x2t-wasm was downloaded, but ONLYOFFICE assets require Docker to extract."
fi
