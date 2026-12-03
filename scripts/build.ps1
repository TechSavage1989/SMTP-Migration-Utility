<#
.SYNOPSIS
    Builds dist\SmtpMigrationUtility.exe from source (Windows, Go 1.20.x, Python 3).

    .\scripts\build.ps1                  # version from VERSION
    .\scripts\build.ps1 -Version 1.2.3

    Go 1.20 is the last Go release whose programs run on Windows Server 2012 / 2012 R2,
    so do not raise the Go version in CI without dropping that support on purpose.
#>
param(
    [string]$Version,
    [string]$OutputDir = (Join-Path (Split-Path -Parent $PSScriptRoot) 'dist')
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Push-Location $root
try {
    if (-not $Version) { $Version = (Get-Content (Join-Path $root 'VERSION') -Raw).Trim() }
    if ($Version -notmatch '^\d+\.\d+\.\d+$') { throw "Version must be X.Y.Z, got '$Version'." }
    $goVersion = (& go version)
    if ($goVersion -notmatch 'go1\.20\.') { Write-Warning "$goVersion is not Go 1.20.x. The result may not run on Windows Server 2012." }
    & python (Join-Path $root 'scripts\build_resources.py') --version $Version
    if ($LASTEXITCODE -ne 0) { throw 'Building the version resource failed.' }
    if (-not (Test-Path $OutputDir)) { New-Item -ItemType Directory -Path $OutputDir | Out-Null }
    $exe = Join-Path $OutputDir 'SmtpMigrationUtility.exe'
    $env:GOOS = 'windows'; $env:GOARCH = 'amd64'; $env:CGO_ENABLED = '0'
    & go build -trimpath -ldflags "-H windowsgui -s -w -X main.version=$Version" -o $exe ./src
    if ($LASTEXITCODE -ne 0) { throw 'go build failed.' }
    Write-Output $exe
}
finally {
    Remove-Item (Join-Path $root 'src\rsrc_windows_amd64.syso') -ErrorAction SilentlyContinue
    Pop-Location
}
