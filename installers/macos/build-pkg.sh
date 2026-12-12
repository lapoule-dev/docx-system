#!/bin/bash
# =============================================================================
# macOS Package Builder for DocX MCP Server
# Creates a signed .pkg installer with optional notarization: docx-mcp, docx-cli,
# docx-word-bridge and the Word add-in (sideloaded for the logged-in user)
# =============================================================================

set -euo pipefail

# -----------------------------------------------------------------------------
# Configuration
# -----------------------------------------------------------------------------
APP_NAME="DocX MCP Server"
APP_IDENTIFIER="com.docxmcp.server"
CLI_IDENTIFIER="com.docxmcp.cli"
BRIDGE_IDENTIFIER="com.docxmcp.word-bridge"
ADDIN_SHARE="/usr/local/share/docx-mcp/word-addin"
INSTALL_LOCATION="/usr/local/bin"

# Default values (can be overridden via environment or arguments)
VERSION="${VERSION:-0.0.0}"
ARCH="${ARCH:-arm64}"
SIGNING_IDENTITY="${SIGNING_IDENTITY:-}"
INSTALLER_SIGNING_IDENTITY="${INSTALLER_SIGNING_IDENTITY:-}"
NOTARIZE="${NOTARIZE:-false}"
APPLE_ID="${APPLE_ID:-}"
APPLE_TEAM_ID="${APPLE_TEAM_ID:-}"
NOTARYTOOL_PASSWORD="${NOTARYTOOL_PASSWORD:-}"

# Paths
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_ROOT="$(cd "${SCRIPT_DIR}/../.." && pwd)"
DIST_DIR="${PROJECT_ROOT}/dist"
BUILD_DIR="${DIST_DIR}/pkg-build-${ARCH}"
OUTPUT_DIR="${DIST_DIR}/installers"

# Binaries
BINARY_DIR="${DIST_DIR}/macos-${ARCH}"
MCP_BINARY="${BINARY_DIR}/docx-mcp"
CLI_BINARY="${BINARY_DIR}/docx-cli"
BRIDGE_BINARY="${BINARY_DIR}/docx-word-bridge"
ADDIN_MANIFEST="${PROJECT_ROOT}/website/public/word-addin/manifest.xml"

# -----------------------------------------------------------------------------
# Helper Functions
# -----------------------------------------------------------------------------
log() {
    echo "[$(date '+%Y-%m-%d %H:%M:%S')] $*"
}

error() {
    echo "[ERROR] $*" >&2
    exit 1
}

cleanup() {
    log "Cleaning up build directory..."
    rm -rf "${BUILD_DIR}"
}

# -----------------------------------------------------------------------------
# Argument Parsing
# -----------------------------------------------------------------------------
usage() {
    cat <<EOF
Usage: $(basename "$0") [OPTIONS]

Build a signed macOS .pkg installer for DocX MCP Server

Options:
    -v, --version VERSION       Application version (default: ${VERSION})
    -a, --arch ARCH             Architecture: arm64 or x64 (default: ${ARCH})
    -s, --sign IDENTITY         Developer ID Application certificate identity
    -i, --installer-sign ID     Developer ID Installer certificate identity
    -n, --notarize              Enable notarization (API key or Apple ID, see notarize.sh)
    --apple-id EMAIL            Apple ID for notarization
    --team-id TEAM_ID           Apple Developer Team ID
    --password PASSWORD         App-specific password or keychain reference
    -h, --help                  Show this help message

Environment Variables:
    VERSION                     Application version
    ARCH                        Target architecture
    SIGNING_IDENTITY            Developer ID Application certificate
    INSTALLER_SIGNING_IDENTITY  Developer ID Installer certificate
    NOTARIZE                    Set to 'true' to enable notarization
    APPLE_ID                    Apple ID email
    APPLE_TEAM_ID               Developer Team ID
    NOTARYTOOL_PASSWORD         App-specific password
    APPLE_API_KEY_PATH          App Store Connect API key (.p8), instead of Apple ID
    APPLE_API_KEY_ID            API key ID
    APPLE_API_ISSUER_ID         API key issuer ID

Examples:
    # Unsigned build
    ./build-pkg.sh -v 1.0.0 -a arm64

    # Signed build
    ./build-pkg.sh -v 1.0.0 -a arm64 -s "Developer ID Application: Company (TEAMID)"

    # Signed and notarized
    ./build-pkg.sh -v 1.0.0 -a arm64 \\
        -s "Developer ID Application: Company (TEAMID)" \\
        -i "Developer ID Installer: Company (TEAMID)" \\
        -n --apple-id "dev@company.com" --team-id "TEAMID" --password "@keychain:AC_PASSWORD"

EOF
    exit 0
}

while [[ $# -gt 0 ]]; do
    case $1 in
        -v|--version) VERSION="$2"; shift 2 ;;
        -a|--arch) ARCH="$2"; shift 2 ;;
        -s|--sign) SIGNING_IDENTITY="$2"; shift 2 ;;
        -i|--installer-sign) INSTALLER_SIGNING_IDENTITY="$2"; shift 2 ;;
        -n|--notarize) NOTARIZE="true"; shift ;;
        --apple-id) APPLE_ID="$2"; shift 2 ;;
        --team-id) APPLE_TEAM_ID="$2"; shift 2 ;;
        --password) NOTARYTOOL_PASSWORD="$2"; shift 2 ;;
        -h|--help) usage ;;
        *) error "Unknown option: $1" ;;
    esac
done

# Update paths after argument parsing
BUILD_DIR="${DIST_DIR}/pkg-build-${ARCH}"
BINARY_DIR="${DIST_DIR}/macos-${ARCH}"
MCP_BINARY="${BINARY_DIR}/docx-mcp"
CLI_BINARY="${BINARY_DIR}/docx-cli"
BRIDGE_BINARY="${BINARY_DIR}/docx-word-bridge"

case "${ARCH}" in
    arm64) HOST_ARCHS="arm64" ;;
    x64) HOST_ARCHS="x86_64" ;;
    *) HOST_ARCHS="arm64,x86_64" ;;
esac

# -----------------------------------------------------------------------------
# Validation
# -----------------------------------------------------------------------------
log "Validating configuration..."

[[ -f "${MCP_BINARY}" ]] || error "MCP binary not found: ${MCP_BINARY}"
[[ -f "${BRIDGE_BINARY}" ]] || error "Word bridge binary not found: ${BRIDGE_BINARY}"
[[ -f "${ADDIN_MANIFEST}" ]] || error "Word add-in manifest not found: ${ADDIN_MANIFEST}"

if [[ "${NOTARIZE}" == "true" ]]; then
    [[ -n "${SIGNING_IDENTITY}" ]] || error "Code signing identity (Developer ID Application) required for notarization"
    [[ -n "${INSTALLER_SIGNING_IDENTITY}" ]] || error "Installer signing identity (Developer ID Installer) required for notarization"
    # Credentials are checked by notarize.sh (API key or Apple ID).
fi

# -----------------------------------------------------------------------------
# Preparation
# -----------------------------------------------------------------------------
log "Building DocX MCP Server ${VERSION} for macOS ${ARCH}"
log "Output directory: ${OUTPUT_DIR}"

trap cleanup EXIT
mkdir -p "${BUILD_DIR}" "${OUTPUT_DIR}"

# Package structure
PKG_ROOT="${BUILD_DIR}/root"
PKG_SCRIPTS="${BUILD_DIR}/scripts"
mkdir -p "${PKG_ROOT}${INSTALL_LOCATION}"
mkdir -p "${PKG_SCRIPTS}"

# -----------------------------------------------------------------------------
# Code Signing
# -----------------------------------------------------------------------------
sign_binary() {
    local binary="$1"
    local identifier="$2"

    if [[ -n "${SIGNING_IDENTITY}" ]]; then
        log "Signing ${binary}..."
        codesign --force --options runtime --timestamp \
            --sign "${SIGNING_IDENTITY}" \
            --identifier "${identifier}" \
            "${binary}"

        log "Verifying signature..."
        codesign --verify --strict --verbose=2 "${binary}"
        # Notarization requires the hardened runtime and a secure timestamp.
        codesign --display --verbose=4 "${binary}" 2>&1 | grep -q "flags=.*runtime" \
            || error "${binary}: hardened runtime missing"
        codesign --display --verbose=4 "${binary}" 2>&1 | grep -q "^Timestamp=" \
            || error "${binary}: secure timestamp missing"
    else
        log "Skipping code signing (no identity provided)"
    fi
}

# -----------------------------------------------------------------------------
# Build Package
# -----------------------------------------------------------------------------
log "Copying binaries..."
cp "${MCP_BINARY}" "${PKG_ROOT}${INSTALL_LOCATION}/"
chmod 755 "${PKG_ROOT}${INSTALL_LOCATION}/docx-mcp"

if [[ -f "${CLI_BINARY}" ]]; then
    cp "${CLI_BINARY}" "${PKG_ROOT}${INSTALL_LOCATION}/"
    chmod 755 "${PKG_ROOT}${INSTALL_LOCATION}/docx-cli"
fi

cp "${BRIDGE_BINARY}" "${PKG_ROOT}${INSTALL_LOCATION}/docx-word-bridge"
chmod 755 "${PKG_ROOT}${INSTALL_LOCATION}/docx-word-bridge"

mkdir -p "${PKG_ROOT}${ADDIN_SHARE}"
cp "${ADDIN_MANIFEST}" "${PKG_ROOT}${ADDIN_SHARE}/manifest.xml"
chmod 644 "${PKG_ROOT}${ADDIN_SHARE}/manifest.xml"
cat > "${PKG_ROOT}${ADDIN_SHARE}/uninstall.sh" <<'SCRIPT'
#!/bin/bash
# Remove the docx-mcp Word add-in for the current user (run without sudo).
set -u
pkill -x docx-word-bridge 2>/dev/null || true
/usr/local/bin/docx-word-bridge cert uninstall || true
rm -f "$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef/docx-mcp-live.manifest.xml"
rm -rf "$HOME/Library/Application Support/docx-mcp/word-bridge"
echo "docx-mcp Word add-in removed for $(whoami). Restart Word."
SCRIPT
chmod 755 "${PKG_ROOT}${ADDIN_SHARE}/uninstall.sh"

# Sign binaries before packaging
sign_binary "${PKG_ROOT}${INSTALL_LOCATION}/docx-word-bridge" "${BRIDGE_IDENTIFIER}"
sign_binary "${PKG_ROOT}${INSTALL_LOCATION}/docx-mcp" "${APP_IDENTIFIER}"
if [[ -f "${PKG_ROOT}${INSTALL_LOCATION}/docx-cli" ]]; then
    sign_binary "${PKG_ROOT}${INSTALL_LOCATION}/docx-cli" "${CLI_IDENTIFIER}"
fi

# Create postinstall script
cat > "${PKG_SCRIPTS}/postinstall" <<'SCRIPT'
#!/bin/bash
# Post-installation script for DocX MCP Server

# Ensure binaries are executable
chmod 755 /usr/local/bin/docx-mcp 2>/dev/null || true
chmod 755 /usr/local/bin/docx-cli 2>/dev/null || true
chmod 755 /usr/local/bin/docx-word-bridge 2>/dev/null || true

# Word add-in, for the logged-in user, in their GUI session.
ADDIN_SHARE=/usr/local/share/docx-mcp/word-addin
CONSOLE_USER=$(stat -f%Su /dev/console)
if [[ -n "${CONSOLE_USER}" && "${CONSOLE_USER}" != "root" && "${CONSOLE_USER}" != "loginwindow" ]]; then
    CONSOLE_UID=$(id -u "${CONSOLE_USER}")
    CONSOLE_HOME=$(dscl . -read "/Users/${CONSOLE_USER}" NFSHomeDirectory | awk '{print $2}')
    as_console_user() { launchctl asuser "${CONSOLE_UID}" sudo -u "${CONSOLE_USER}" "$@"; }

    # Sideload the add-in into Word for Mac.
    WEF="${CONSOLE_HOME}/Library/Containers/com.microsoft.Word/Data/Documents/wef"
    as_console_user mkdir -p "${WEF}"
    as_console_user cp "${ADDIN_SHARE}/manifest.xml" "${WEF}/docx-mcp-live.manifest.xml"

    # Trust the bridge's local CA (macOS asks for the user's password).
    if ! as_console_user /usr/local/bin/docx-word-bridge cert install; then
        echo "Could not trust the local certificate: run 'docx-word-bridge cert install' in Terminal."
    fi
fi

# Create sessions directory for current user
if [[ -n "${USER}" ]] && [[ "${USER}" != "root" ]]; then
    USER_HOME=$(eval echo "~${USER}")
    mkdir -p "${USER_HOME}/.docx-mcp/sessions" 2>/dev/null || true
    chown -R "${USER}" "${USER_HOME}/.docx-mcp" 2>/dev/null || true
fi

echo "DocX MCP Server installed successfully!"
echo "Run 'docx-mcp --help' or 'docx-cli --help' for usage information."

exit 0
SCRIPT
chmod 755 "${PKG_SCRIPTS}/postinstall"

# Build component package
COMPONENT_PKG="${BUILD_DIR}/DocxMcp-component.pkg"
log "Building component package..."
pkgbuild \
    --root "${PKG_ROOT}" \
    --scripts "${PKG_SCRIPTS}" \
    --identifier "${APP_IDENTIFIER}" \
    --version "${VERSION}" \
    --install-location "/" \
    "${COMPONENT_PKG}"

# Create distribution XML for nice installer UI
DISTRIBUTION_XML="${BUILD_DIR}/distribution.xml"
cat > "${DISTRIBUTION_XML}" <<EOF
<?xml version="1.0" encoding="utf-8"?>
<installer-gui-script minSpecVersion="2">
    <title>${APP_NAME}</title>
    <organization>${APP_IDENTIFIER}</organization>
    <domains enable_localSystem="true" enable_currentUserHome="false"/>
    <options customize="never" require-scripts="false" hostArchitectures="${HOST_ARCHS}"/>

    <welcome file="welcome.html"/>
    <license file="license.html"/>
    <conclusion file="conclusion.html"/>

    <choices-outline>
        <line choice="default">
            <line choice="com.docxmcp.pkg"/>
        </line>
    </choices-outline>

    <choice id="default"/>
    <choice id="com.docxmcp.pkg" visible="false">
        <pkg-ref id="${APP_IDENTIFIER}"/>
    </choice>

    <pkg-ref id="${APP_IDENTIFIER}" version="${VERSION}" onConclusion="none">DocxMcp-component.pkg</pkg-ref>
</installer-gui-script>
EOF

# Create resources for installer UI
RESOURCES_DIR="${BUILD_DIR}/resources"
mkdir -p "${RESOURCES_DIR}"

cat > "${RESOURCES_DIR}/welcome.html" <<EOF
<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <style>
        body { font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; padding: 20px; }
        h1 { color: #1a73e8; }
        .version { color: #666; font-size: 14px; }
        ul { line-height: 1.8; }
    </style>
</head>
<body>
    <h1>DocX MCP Server</h1>
    <p class="version">Version ${VERSION}</p>
    <p>Welcome to the DocX MCP Server installer.</p>
    <p>This package will install:</p>
    <ul>
        <li><strong>docx-mcp</strong> - MCP server for AI-powered Word document manipulation (storage engine built-in)</li>
        <li><strong>docx-cli</strong> - Command-line interface for direct operations (storage engine built-in)</li>
        <li><strong>docx-word-bridge</strong> - Local relay between docx-mcp and Microsoft Word (started on demand)</li>
        <li><strong>Word add-in</strong> - Shows docx-mcp edits live in Word, installed for your account (macOS asks for your password to trust a local certificate)</li>
    </ul>
    <p>The tools will be installed to <code>/usr/local/bin</code> and will be available from the terminal immediately after installation.</p>
</body>
</html>
EOF

cat > "${RESOURCES_DIR}/license.html" <<EOF
<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <style>
        body { font-family: -apple-system, BlinkMacSystemFont, monospace; padding: 20px; font-size: 12px; }
        pre { white-space: pre-wrap; }
    </style>
</head>
<body>
<pre>
$(cat "${PROJECT_ROOT}/LICENSE" 2>/dev/null || echo "MIT License - See project repository for full license text.")
</pre>
</body>
</html>
EOF

cat > "${RESOURCES_DIR}/conclusion.html" <<EOF
<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <style>
        body { font-family: -apple-system, BlinkMacSystemFont, sans-serif; padding: 20px; }
        h1 { color: #34a853; }
        pre {
            background: #2d2d2d;
            color: #f8f8f2;
            padding: 12px 16px;
            border-radius: 8px;
            font-family: 'SF Mono', Menlo, Monaco, monospace;
            font-size: 13px;
            overflow-x: auto;
        }
    </style>
</head>
<body>
    <h1>Installation Complete</h1>
    <p>DocX MCP Server has been installed successfully!</p>

    <p><strong>Quick Start:</strong></p>
    <p>Open Terminal and run:</p>
    <pre>docx-mcp --help
docx-cli --help</pre>

    <p><strong>Word add-in:</strong> restart Word, then open <em>Home › docx-mcp › Live mirror</em> in the document to show live.
    If the certificate prompt was dismissed, run <code>docx-word-bridge cert install</code>.
    Remove it with <code>/usr/local/share/docx-mcp/word-addin/uninstall.sh</code>.</p>

    <p>For documentation and updates, visit:</p>
    <p><a href="https://github.com/valdo404/docx-mcp">https://github.com/valdo404/docx-mcp</a></p>
</body>
</html>
EOF

# Build final product package
OUTPUT_PKG="${OUTPUT_DIR}/docx-mcp-${VERSION}-${ARCH}.pkg"
log "Building product package..."

PRODUCTBUILD_ARGS=(
    --distribution "${DISTRIBUTION_XML}"
    --resources "${RESOURCES_DIR}"
    --package-path "${BUILD_DIR}"
)

if [[ -n "${INSTALLER_SIGNING_IDENTITY}" ]]; then
    PRODUCTBUILD_ARGS+=(--sign "${INSTALLER_SIGNING_IDENTITY}")
fi

PRODUCTBUILD_ARGS+=("${OUTPUT_PKG}")

productbuild "${PRODUCTBUILD_ARGS[@]}"

log "Package created: ${OUTPUT_PKG}"

# -----------------------------------------------------------------------------
# Notarization
# -----------------------------------------------------------------------------
if [[ "${NOTARIZE}" == "true" ]]; then
    APPLE_ID="${APPLE_ID}" APPLE_TEAM_ID="${APPLE_TEAM_ID}" NOTARYTOOL_PASSWORD="${NOTARYTOOL_PASSWORD}" \
        "${SCRIPT_DIR}/notarize.sh" "${OUTPUT_PKG}"
fi

# -----------------------------------------------------------------------------
# Verification
# -----------------------------------------------------------------------------
log "Package details:"
pkgutil --payload-files "${OUTPUT_PKG}" | head -20

if [[ -n "${INSTALLER_SIGNING_IDENTITY}" ]]; then
    log "Signature verification:"
    pkgutil --check-signature "${OUTPUT_PKG}"
fi

log "Build complete!"
log "Output: ${OUTPUT_PKG}"

# Don't cleanup on success - keep for debugging
trap - EXIT
