# macOS signing and notarization

The macOS installer (`docx-mcp-<version>-universal.dmg`, wrapping the `.pkg`) is
built by the manual `installer-macos` job of `.github/workflows/docker-build.yml`:

1. `docx-mcp`, `docx-cli` and `docx-word-bridge` are signed with the **Developer ID
   Application** certificate, hardened runtime and secure timestamp (checked).
2. The `.pkg` is signed with the **Developer ID Installer** certificate, submitted to
   Apple's notary service, stapled and checked by Gatekeeper (`spctl`).
3. The `.dmg` is signed (timestamped), notarized, stapled and checked too.

`installers/macos/notarize.sh` does the submission (`notarytool --wait`), prints
Apple's log when a submission is rejected, staples and runs `spctl`. Tag builds
(`v*`, or variable `MACOS_NOTARIZATION_REQUIRED=true`) fail when signing or
notarization is not configured; other manual builds stay unsigned with a notice.

## Secrets

| Secret | Content |
|--------|---------|
| `APPLE_CERTIFICATE` / `APPLE_CERTIFICATE_PASSWORD` | Developer ID Application certificate (.p12, base64) and its password |
| `APPLE_INSTALLER_CERTIFICATE` / `APPLE_INSTALLER_CERTIFICATE_PASSWORD` | Developer ID Installer certificate (.p12, base64) and its password |
| `APPLE_API_KEY` | App Store Connect API key (`AuthKey_XXXX.p8`, raw or base64), role *Developer* is enough. Recommended. |
| `APPLE_API_KEY_ID` / `APPLE_API_ISSUER_ID` | Key ID and issuer ID (issuer omitted for an individual key) |
| `APPLE_ID` / `APPLE_TEAM_ID` / `APPLE_APP_SPECIFIC_PASSWORD` | Alternative to the API key: Apple ID, team ID, app-specific password |

Both certificates are created in the Apple Developer account (Certificates,
Identifiers & Profiles; the Account Holder must create Developer ID certificates)
and exported from Keychain Access as .p12: `base64 -i cert.p12 | pbcopy`.

## Local build

```bash
./publish.sh macos-arm64
VERSION=1.2.3 ARCH=arm64 NOTARIZE=true \
  SIGNING_IDENTITY="Developer ID Application: Name (TEAMID)" \
  INSTALLER_SIGNING_IDENTITY="Developer ID Installer: Name (TEAMID)" \
  APPLE_API_KEY_PATH=~/keys/AuthKey_XXXX.p8 APPLE_API_KEY_ID=XXXX APPLE_API_ISSUER_ID=... \
  ./installers/macos/build-dmg.sh
```

## Check a download

```bash
spctl --assess --type open --context context:primary-signature -v docx-mcp-1.2.3-universal.dmg
xcrun stapler validate docx-mcp-1.2.3-universal.dmg
pkgutil --check-signature docx-mcp-1.2.3-universal.pkg
```
