# Windows code signing (Authenticode)

Every Windows executable we ship is signed: `docx-mcp.exe`, `docx-cli.exe`,
`docx-word-bridge.exe`, the setup program and its uninstaller. Signing happens in
the manual `installer-windows` job of `.github/workflows/docker-build.yml`:

1. **Configure Authenticode signing** picks the mode and fails a build that must be
   signed (tag `v*`, or variable `WINDOWS_SIGNING_REQUIRED=true`) when none is set up.
2. **Sign binaries** signs the three executables before they are packaged.
3. Inno Setup signs `docx-mcp-<version>-<arch>-setup.exe` and its uninstaller through
   its `SignTool` hook (`/DSignInstaller`, `SignedUninstaller=yes`).
4. **Verify** steps fail unless every file has a valid, timestamped signature.

All signatures go through `.github/scripts/sign-windows.ps1` (signtool, SHA-256,
RFC 3161 timestamp, retries). `.github/scripts/verify-windows-signatures.ps1` checks them.
Without any configuration (and outside tag builds) the installer is built unsigned
with a warning.

## Choosing a mode

Repository variable `WINDOWS_SIGNING_MODE` (Settings › Secrets and variables › Actions › Variables):

| Mode | When | Configuration |
|------|------|---------------|
| `artifact-signing` | Azure Artifact Signing (formerly Trusted Signing). Monthly subscription, no hardware, keys in Microsoft's HSM, works unattended in CI. Check the identity-validation eligibility for your organization or country first. | Variables `AZURE_CLIENT_ID`, `AZURE_TENANT_ID`, `AZURE_SUBSCRIPTION_ID` (app registration with a federated credential for this repository, the *Certificate Profile Signer* role of the signing account), `ARTIFACT_SIGNING_ENDPOINT` (e.g. `https://weu.codesigning.azure.net`), `ARTIFACT_SIGNING_ACCOUNT`, `ARTIFACT_SIGNING_PROFILE`. Optional `ARTIFACT_SIGNING_PACKAGE` (NuGet package holding `Azure.CodeSigning.Dlib.dll`, default `Microsoft.Trusted.Signing.Client`). |
| `thumbprint` | OV/EV certificate whose key lives in a cloud HSM or token exposed as a Windows key storage provider (SSL.com eSigner, DigiCert KeyLocker, ...). | Variable `WINDOWS_CERT_THUMBPRINT`, plus a workflow step, before *Sign binaries*, that installs and logs in the provider's client so that the certificate appears in the store. |
| `pfx` | Existing certificate exported with its key, or a self-signed test certificate. CAs no longer issue new code-signing keys as files (June 2023 baseline requirements). | Secrets `WINDOWS_CERTIFICATE` (base64 PFX) and `WINDOWS_CERTIFICATE_PASSWORD`. Used automatically when the mode is unset and the secret exists. |
| `none` | Development builds. | — |

Optional variable `WINDOWS_TIMESTAMP_URL` overrides the timestamp server
(default `http://timestamp.digicert.com`, `http://timestamp.acs.microsoft.com` for
Artifact Signing).

## SmartScreen

A valid signature removes the "unknown publisher" warning; SmartScreen reputation is
then built per certificate as the installer gets downloaded. Artifact Signing and EV
certificates usually gain it fastest.

## Local check

```powershell
Get-AuthenticodeSignature .\docx-mcp-1.2.3-x64-setup.exe | Format-List Status, SignerCertificate, TimeStamperCertificate
.github\scripts\verify-windows-signatures.ps1 "C:\Users\me\AppData\Local\Programs\DocxMcp"
```
