<#
.SYNOPSIS
  Fail unless every PE file (.exe, .dll) under the given paths carries a valid,
  timestamped Authenticode signature.
#>
param(
    [Parameter(Mandatory = $true, ValueFromRemainingArguments = $true)]
    [string[]] $Paths
)

$ErrorActionPreference = 'Stop'

$files = foreach ($p in $Paths) {
    if (Test-Path -LiteralPath $p -PathType Container) {
        Get-ChildItem -LiteralPath $p -Recurse -File -Include *.exe, *.dll
    } elseif (Test-Path -LiteralPath $p) {
        Get-Item -LiteralPath $p
    } else {
        throw "Path not found: $p"
    }
}

if (-not $files) { throw "No executable found under: $($Paths -join ', ')" }

$failures = @()
foreach ($f in $files) {
    $sig = Get-AuthenticodeSignature -LiteralPath $f.FullName
    $signer = if ($sig.SignerCertificate) { $sig.SignerCertificate.Subject } else { '-' }
    if ($sig.Status -ne 'Valid') {
        $failures += "$($f.FullName): $($sig.Status) $($sig.StatusMessage)"
    } elseif (-not $sig.TimeStamperCertificate) {
        $failures += "$($f.FullName): signed but not timestamped"
    } else {
        Write-Host "OK  $($f.FullName)  [$signer]"
    }
}

if ($failures) {
    $failures | ForEach-Object { Write-Host "::error::$_" }
    throw "$($failures.Count) unsigned or invalid file(s)."
}
Write-Host "All $(@($files).Count) file(s) are signed and timestamped."
