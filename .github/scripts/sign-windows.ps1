<#
.SYNOPSIS
  Authenticode-sign Windows binaries with signtool (SHA-256 + RFC 3161 timestamp).

.DESCRIPTION
  Single entry point for every signature made in CI: the NativeAOT executables
  (docx-mcp.exe, docx-cli.exe, docx-word-bridge.exe), and, through Inno Setup's
  SignTool hook (pwsh -File sign-windows.ps1 $f), the setup program and its
  uninstaller.

  The signing backend is chosen by WINDOWS_SIGNING_MODE:

    thumbprint        Certificate in the Windows certificate store, key held by a
                      provider KSP (SSL.com eSigner, DigiCert KeyLocker, Certum
                      SimplySign, hardware token...). Needs WINDOWS_CERT_THUMBPRINT.
                      The provider's client must be installed and logged in by an
                      earlier workflow step.
    pfx               Certificate + private key in a PFX file (legacy: since June
                      2023 CAs only issue code-signing keys on hardware/HSM, so
                      this suits existing certificates or self-signed tests).
                      Needs WINDOWS_PFX_PATH and WINDOWS_PFX_PASSWORD.
    artifact-signing  Azure Artifact Signing (formerly Trusted Signing) through
                      signtool's /dlib. Needs ARTIFACT_SIGNING_DLIB (path to
                      Azure.CodeSigning.Dlib.dll) and ARTIFACT_SIGNING_METADATA
                      (path to the metadata.json). Azure credentials come from the
                      environment (azure/login).
    none / empty      No signing. Fails when WINDOWS_SIGNING_REQUIRED is "true".

  WINDOWS_TIMESTAMP_URL overrides the RFC 3161 timestamp server.
#>
param(
    [Parameter(Mandatory = $true, ValueFromRemainingArguments = $true)]
    [string[]] $Files
)

$ErrorActionPreference = 'Stop'

function Find-SignTool {
    $onPath = Get-Command signtool.exe -ErrorAction SilentlyContinue
    if ($onPath) { return $onPath.Source }
    $kits = Join-Path ${env:ProgramFiles(x86)} 'Windows Kits\10\bin'
    # x64 signtool: the Artifact Signing dlib is x64, and arm64 binaries are
    # signed the same way as x64 ones (the signature is architecture-neutral).
    $candidate = Get-ChildItem -Path $kits -Filter signtool.exe -Recurse -ErrorAction SilentlyContinue |
        Where-Object { $_.FullName -match '\\x64\\signtool\.exe$' } |
        Sort-Object FullName -Descending |
        Select-Object -First 1
    if (-not $candidate) { throw "signtool.exe not found (Windows SDK missing)." }
    return $candidate.FullName
}

$mode = "$env:WINDOWS_SIGNING_MODE".Trim().ToLowerInvariant()
$required = "$env:WINDOWS_SIGNING_REQUIRED".Trim().ToLowerInvariant() -eq 'true'

if ($mode -eq '' -or $mode -eq 'none') {
    if ($required) {
        throw "Signing is required for this build but WINDOWS_SIGNING_MODE is not configured."
    }
    Write-Warning "WINDOWS_SIGNING_MODE not configured: leaving $($Files.Count) file(s) unsigned."
    exit 0
}

$signArgs = @('sign', '/fd', 'sha256', '/td', 'sha256', '/v')
switch ($mode) {
    'thumbprint' {
        if (-not $env:WINDOWS_CERT_THUMBPRINT) { throw "WINDOWS_CERT_THUMBPRINT is required in thumbprint mode." }
        $timestamp = if ($env:WINDOWS_TIMESTAMP_URL) { $env:WINDOWS_TIMESTAMP_URL } else { 'http://timestamp.digicert.com' }
        $signArgs += @('/sha1', $env:WINDOWS_CERT_THUMBPRINT, '/tr', $timestamp)
    }
    'pfx' {
        if (-not $env:WINDOWS_PFX_PATH -or -not (Test-Path $env:WINDOWS_PFX_PATH)) { throw "WINDOWS_PFX_PATH must point to the PFX file." }
        $timestamp = if ($env:WINDOWS_TIMESTAMP_URL) { $env:WINDOWS_TIMESTAMP_URL } else { 'http://timestamp.digicert.com' }
        $signArgs += @('/f', $env:WINDOWS_PFX_PATH, '/tr', $timestamp)
        if ($env:WINDOWS_PFX_PASSWORD) { $signArgs += @('/p', $env:WINDOWS_PFX_PASSWORD) }
    }
    'artifact-signing' {
        if (-not $env:ARTIFACT_SIGNING_DLIB -or -not (Test-Path $env:ARTIFACT_SIGNING_DLIB)) {
            throw "ARTIFACT_SIGNING_DLIB must point to Azure.CodeSigning.Dlib.dll."
        }
        if (-not $env:ARTIFACT_SIGNING_METADATA -or -not (Test-Path $env:ARTIFACT_SIGNING_METADATA)) {
            throw "ARTIFACT_SIGNING_METADATA must point to the signing metadata.json."
        }
        $timestamp = if ($env:WINDOWS_TIMESTAMP_URL) { $env:WINDOWS_TIMESTAMP_URL } else { 'http://timestamp.acs.microsoft.com' }
        $signArgs += @('/tr', $timestamp, '/dlib', $env:ARTIFACT_SIGNING_DLIB, '/dmdf', $env:ARTIFACT_SIGNING_METADATA)
    }
    default { throw "Unknown WINDOWS_SIGNING_MODE '$mode' (expected thumbprint, pfx, artifact-signing or none)." }
}

$signtool = Find-SignTool
foreach ($file in $Files) {
    $path = (Resolve-Path -LiteralPath $file.Trim('"')).Path
    Write-Host "Signing $path"
    # Timestamp servers fail transiently: retry a few times.
    $ok = $false
    for ($attempt = 1; $attempt -le 4 -and -not $ok; $attempt++) {
        & $signtool @signArgs $path
        if ($LASTEXITCODE -eq 0) { $ok = $true } elseif ($attempt -lt 4) { Start-Sleep -Seconds (5 * $attempt) }
    }
    if (-not $ok) { throw "signtool failed for $path" }
}
