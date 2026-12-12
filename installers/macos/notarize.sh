#!/bin/bash
# =============================================================================
# Notarize a signed .pkg or .dmg with Apple, staple the ticket, check Gatekeeper.
#
#   notarize.sh <file>
#
# Credentials (first match wins):
#   App Store Connect API key (recommended for CI):
#     APPLE_API_KEY_PATH   path to the AuthKey_XXXX.p8 file
#     APPLE_API_KEY_ID     key ID
#     APPLE_API_ISSUER_ID  issuer ID (omit for an individual key)
#   Apple ID:
#     APPLE_ID, APPLE_TEAM_ID, NOTARYTOOL_PASSWORD (app-specific password)
# =============================================================================

set -euo pipefail

FILE="${1:?usage: notarize.sh <file.pkg|file.dmg>}"
[[ -f "${FILE}" ]] || { echo "[ERROR] Not found: ${FILE}" >&2; exit 1; }

log() { echo "[$(date '+%H:%M:%S')] [notarize] $*"; }
error() { echo "[ERROR] [notarize] $*" >&2; exit 1; }

AUTH=()
if [[ -n "${APPLE_API_KEY_PATH:-}" ]]; then
    [[ -f "${APPLE_API_KEY_PATH}" ]] || error "APPLE_API_KEY_PATH does not exist"
    [[ -n "${APPLE_API_KEY_ID:-}" ]] || error "APPLE_API_KEY_ID is required with APPLE_API_KEY_PATH"
    AUTH=(--key "${APPLE_API_KEY_PATH}" --key-id "${APPLE_API_KEY_ID}")
    if [[ -n "${APPLE_API_ISSUER_ID:-}" ]]; then
        AUTH+=(--issuer "${APPLE_API_ISSUER_ID}")
    fi
elif [[ -n "${APPLE_ID:-}" ]]; then
    [[ -n "${APPLE_TEAM_ID:-}" && -n "${NOTARYTOOL_PASSWORD:-}" ]] \
        || error "APPLE_TEAM_ID and NOTARYTOOL_PASSWORD are required with APPLE_ID"
    AUTH=(--apple-id "${APPLE_ID}" --team-id "${APPLE_TEAM_ID}" --password "${NOTARYTOOL_PASSWORD}")
else
    error "No notarization credentials (APPLE_API_KEY_PATH/APPLE_API_KEY_ID or APPLE_ID/APPLE_TEAM_ID/NOTARYTOOL_PASSWORD)"
fi

# Apple refuses unsigned submissions: fail early with a clear message.
case "${FILE}" in
    *.pkg) pkgutil --check-signature "${FILE}" >/dev/null || error "${FILE} is not signed (Developer ID Installer)" ;;
    *.dmg) codesign --verify --strict "${FILE}" || error "${FILE} is not signed (Developer ID Application)" ;;
    *) error "Unsupported file type: ${FILE}" ;;
esac

log "Submitting $(basename "${FILE}")..."
RESULT_JSON="$(mktemp)"
trap 'rm -f "${RESULT_JSON}"' EXIT
set +e
xcrun notarytool submit "${FILE}" "${AUTH[@]}" --wait --timeout 1h --output-format json > "${RESULT_JSON}"
SUBMIT_EXIT=$?
set -e
cat "${RESULT_JSON}"; echo

SUBMISSION_ID="$(plutil -extract id raw -o - "${RESULT_JSON}" 2>/dev/null || true)"
STATUS="$(plutil -extract status raw -o - "${RESULT_JSON}" 2>/dev/null || true)"

if [[ "${SUBMIT_EXIT}" -ne 0 || "${STATUS}" != "Accepted" ]]; then
    if [[ -n "${SUBMISSION_ID}" ]]; then
        log "Notarization log (${SUBMISSION_ID}):"
        xcrun notarytool log "${SUBMISSION_ID}" "${AUTH[@]}" || true
    fi
    error "Notarization failed for $(basename "${FILE}") (status: ${STATUS:-unknown})"
fi

log "Accepted (${SUBMISSION_ID}). Stapling..."
xcrun stapler staple "${FILE}"
xcrun stapler validate "${FILE}"

log "Gatekeeper assessment:"
case "${FILE}" in
    *.pkg) spctl --assess --type install --verbose=2 "${FILE}" ;;
    *.dmg) spctl --assess --type open --context context:primary-signature --verbose=2 "${FILE}" ;;
esac
log "Done: $(basename "${FILE}")"
