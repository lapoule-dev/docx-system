#!/bin/bash
# =============================================================================
# macOS package: docx-mcp Word add-in (live mirror through Office.js)
#
# Installs:
#   /usr/local/bin/docx-word-bridge                  local WSS relay (docx-mcp <-> add-in)
#   /usr/local/share/docx-mcp/word-addin/manifest.xml
#   /usr/local/share/docx-mcp/word-addin/uninstall.sh
# and, for the logged-in user (postinstall):
#   - sideloads the manifest into Word (~/Library/Containers/com.microsoft.Word/Data/Documents/wef)
#   - trusts the local CA (docx-word-bridge cert install; macOS asks for the password)
#
# Env: VERSION, ARCH (arm64 | x64 | universal), BRIDGE_BINARY, MANIFEST,
#      SIGNING_IDENTITY, INSTALLER_SIGNING_IDENTITY,
#      NOTARIZE=true + APPLE_ID, APPLE_TEAM_ID, NOTARYTOOL_PASSWORD
# =============================================================================

set -euo pipefail

IDENTIFIER="dev.lapoule.docx-word-addin"
BRIDGE_IDENTIFIER="dev.lapoule.docx-word-bridge"
VERSION="${VERSION:-0.0.0}"
ARCH="${ARCH:-universal}"
SIGNING_IDENTITY="${SIGNING_IDENTITY:-}"
INSTALLER_SIGNING_IDENTITY="${INSTALLER_SIGNING_IDENTITY:-}"
NOTARIZE="${NOTARIZE:-false}"

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_ROOT="$(cd "${SCRIPT_DIR}/../.." && pwd)"
DIST_DIR="${PROJECT_ROOT}/dist"
BRIDGE_BINARY="${BRIDGE_BINARY:-${DIST_DIR}/macos-${ARCH}/docx-word-bridge}"
MANIFEST="${MANIFEST:-${PROJECT_ROOT}/website/public/word-addin/manifest.xml}"
BUILD_DIR="${DIST_DIR}/word-addin-pkg-${ARCH}"
OUTPUT_DIR="${DIST_DIR}/installers"
OUTPUT_PKG="${OUTPUT_DIR}/docx-word-addin-${VERSION}-macos-${ARCH}.pkg"

log() { echo "[$(date '+%H:%M:%S')] $*"; }
error() { echo "[ERROR] $*" >&2; exit 1; }

[[ -f "${BRIDGE_BINARY}" ]] || error "Bridge binary not found: ${BRIDGE_BINARY}"
[[ -f "${MANIFEST}" ]] || error "Add-in manifest not found: ${MANIFEST}"

case "${ARCH}" in
    arm64) HOST_ARCHS="arm64" ;;
    x64) HOST_ARCHS="x86_64" ;;
    universal) HOST_ARCHS="arm64,x86_64" ;;
    *) error "Unknown ARCH: ${ARCH}" ;;
esac

rm -rf "${BUILD_DIR}"
PKG_ROOT="${BUILD_DIR}/root"
PKG_SCRIPTS="${BUILD_DIR}/scripts"
SHARE="/usr/local/share/docx-mcp/word-addin"
mkdir -p "${PKG_ROOT}/usr/local/bin" "${PKG_ROOT}${SHARE}" "${PKG_SCRIPTS}" "${OUTPUT_DIR}"

log "Payload..."
cp "${BRIDGE_BINARY}" "${PKG_ROOT}/usr/local/bin/docx-word-bridge"
chmod 755 "${PKG_ROOT}/usr/local/bin/docx-word-bridge"
cp "${MANIFEST}" "${PKG_ROOT}${SHARE}/manifest.xml"
chmod 644 "${PKG_ROOT}${SHARE}/manifest.xml"

if [[ -n "${SIGNING_IDENTITY}" ]]; then
    log "Signing docx-word-bridge..."
    codesign --force --options runtime --timestamp --sign "${SIGNING_IDENTITY}" \
        --identifier "${BRIDGE_IDENTIFIER}" "${PKG_ROOT}/usr/local/bin/docx-word-bridge"
    codesign --verify --verbose=2 "${PKG_ROOT}/usr/local/bin/docx-word-bridge"
else
    log "No signing identity: docx-word-bridge left unsigned"
fi

cat > "${PKG_ROOT}${SHARE}/uninstall.sh" <<'SCRIPT'
#!/bin/bash
# Remove the docx-mcp Word add-in for the current user (run without sudo; asks for it once).
set -u
pkill -x docx-word-bridge 2>/dev/null || true
/usr/local/bin/docx-word-bridge cert uninstall || true
rm -f "$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef/docx-mcp-live.manifest.xml"
rm -rf "$HOME/Library/Application Support/docx-mcp/word-bridge"
sudo rm -f /usr/local/bin/docx-word-bridge
sudo rm -rf /usr/local/share/docx-mcp/word-addin
sudo pkgutil --forget dev.lapoule.docx-word-addin >/dev/null 2>&1 || true
echo "docx-mcp Word add-in removed. Restart Word."
SCRIPT
chmod 755 "${PKG_ROOT}${SHARE}/uninstall.sh"

cat > "${PKG_SCRIPTS}/postinstall" <<'SCRIPT'
#!/bin/bash
# Runs as root. Per-user steps run as the console user, in their GUI session.
SHARE=/usr/local/share/docx-mcp/word-addin
CONSOLE_USER=$(stat -f%Su /dev/console)
if [[ -z "${CONSOLE_USER}" || "${CONSOLE_USER}" == "root" || "${CONSOLE_USER}" == "loginwindow" ]]; then
    echo "No logged-in user: run 'docx-word-bridge cert install' and copy ${SHARE}/manifest.xml into Word's wef folder later."
    exit 0
fi
USER_UID=$(id -u "${CONSOLE_USER}")
USER_HOME=$(dscl . -read "/Users/${CONSOLE_USER}" NFSHomeDirectory | awk '{print $2}')
as_user() { launchctl asuser "${USER_UID}" sudo -u "${CONSOLE_USER}" "$@"; }

# Sideload the add-in into Word for Mac.
WEF="${USER_HOME}/Library/Containers/com.microsoft.Word/Data/Documents/wef"
as_user mkdir -p "${WEF}"
as_user cp "${SHARE}/manifest.xml" "${WEF}/docx-mcp-live.manifest.xml"

# Trust the local CA (macOS shows a password prompt in the user's session).
if ! as_user /usr/local/bin/docx-word-bridge cert install; then
    echo "Could not trust the local certificate: run 'docx-word-bridge cert install' in Terminal."
fi
exit 0
SCRIPT
chmod 755 "${PKG_SCRIPTS}/postinstall"

log "Component package..."
pkgbuild --root "${PKG_ROOT}" --scripts "${PKG_SCRIPTS}" --identifier "${IDENTIFIER}" \
    --version "${VERSION}" --install-location "/" "${BUILD_DIR}/component.pkg"

RES="${BUILD_DIR}/resources"
mkdir -p "${RES}"
cat > "${RES}/welcome.html" <<EOF
<!DOCTYPE html><html><head><meta charset="UTF-8"><style>body{font-family:-apple-system,sans-serif;padding:20px}</style></head><body>
<h1>docx-mcp Word add-in</h1><p>Version ${VERSION}</p>
<p>Shows the edits made through docx-mcp live in Microsoft Word for Mac.</p>
<ul>
<li><b>docx-word-bridge</b> (/usr/local/bin): local secure WebSocket relay between docx-mcp and Word. It starts by itself when docx-mcp needs it.</li>
<li>The add-in, loaded into Word for your account.</li>
<li>A local certificate trusted for your account (macOS asks for your password).</li>
</ul></body></html>
EOF
cat > "${RES}/conclusion.html" <<EOF
<!DOCTYPE html><html><head><meta charset="UTF-8"><style>body{font-family:-apple-system,sans-serif;padding:20px}code{background:#eee;padding:1px 4px}</style></head><body>
<h1>Installed</h1>
<p>Restart Word, then in the document to show live open <b>Home › docx-mcp › Live mirror</b> and keep the pane open.</p>
<p>If the certificate prompt was dismissed, run <code>docx-word-bridge cert install</code> in Terminal.</p>
<p>Uninstall: <code>${SHARE}/uninstall.sh</code></p>
</body></html>
EOF
cat > "${RES}/license.html" <<EOF
<!DOCTYPE html><html><head><meta charset="UTF-8"></head><body><pre>
$(cat "${PROJECT_ROOT}/LICENSE" 2>/dev/null || echo "See the project repository for the license.")
</pre></body></html>
EOF

cat > "${BUILD_DIR}/distribution.xml" <<EOF
<?xml version="1.0" encoding="utf-8"?>
<installer-gui-script minSpecVersion="2">
    <title>docx-mcp Word add-in</title>
    <organization>${IDENTIFIER}</organization>
    <domains enable_localSystem="true"/>
    <options customize="never" require-scripts="true" hostArchitectures="${HOST_ARCHS}"/>
    <welcome file="welcome.html"/>
    <license file="license.html"/>
    <conclusion file="conclusion.html"/>
    <choices-outline><line choice="default"><line choice="${IDENTIFIER}"/></line></choices-outline>
    <choice id="default"/>
    <choice id="${IDENTIFIER}" visible="false"><pkg-ref id="${IDENTIFIER}"/></choice>
    <pkg-ref id="${IDENTIFIER}" version="${VERSION}" onConclusion="none">component.pkg</pkg-ref>
</installer-gui-script>
EOF

log "Product package..."
ARGS=(--distribution "${BUILD_DIR}/distribution.xml" --resources "${RES}" --package-path "${BUILD_DIR}")
if [[ -n "${INSTALLER_SIGNING_IDENTITY}" ]]; then
    ARGS+=(--sign "${INSTALLER_SIGNING_IDENTITY}")
fi
productbuild "${ARGS[@]}" "${OUTPUT_PKG}"

if [[ "${NOTARIZE}" == "true" ]]; then
    log "Notarizing..."
    xcrun notarytool submit "${OUTPUT_PKG}" --apple-id "${APPLE_ID}" --team-id "${APPLE_TEAM_ID}" \
        --password "${NOTARYTOOL_PASSWORD}" --wait
    xcrun stapler staple "${OUTPUT_PKG}"
fi

pkgutil --payload-files "${OUTPUT_PKG}"
log "Output: ${OUTPUT_PKG}"
