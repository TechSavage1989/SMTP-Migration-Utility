<#
.SYNOPSIS
    End-to-end checks of the built executable on Windows (CI and local):
      1. Version resource (product name and version the updater relies on).
      2. --extract-scripts writes exactly the embedded app.
      3. --smoke-test: the real window opens with demo data, renders every page,
         saves screenshots, and the update card shows progress and plain-text notes.
      4. --install-update: a wrong digest is refused and nothing changes (negative
         control); the right one replaces the app, keeps one previous version,
         starts the new version and waits for its window.

    .\tests\Test-Package.ps1 -Exe dist\SmtpMigrationUtility.exe -Version 1.0.0 -NextExe dist-next\SmtpMigrationUtility.exe -NextVersion 1.0.1
#>
param(
    [Parameter(Mandatory = $true)][string]$Exe,
    [Parameter(Mandatory = $true)][string]$Version,
    [string]$NextExe,
    [string]$NextVersion,
    [string]$ScreenshotDir,
    [switch]$Signed
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$Exe = (Resolve-Path $Exe).Path
if ($ScreenshotDir) { $ScreenshotDir = [IO.Path]::GetFullPath((Join-Path (Get-Location).Path $ScreenshotDir)) }
$failures = New-Object System.Collections.Generic.List[string]
function Check([bool]$Condition, [string]$Text) {
    if ($Condition) { Write-Host "PASS  $Text" -ForegroundColor Green } else { Write-Host "FAIL  $Text" -ForegroundColor Red; $failures.Add($Text) }
}
function Get-Sha([string]$Path) { (Get-FileHash -Algorithm SHA256 -LiteralPath $Path).Hash.ToLowerInvariant() }
function Invoke-Exe([string]$Path, [string]$Arguments, [int]$TimeoutSec = 180) {
    $p = Start-Process -FilePath $Path -ArgumentList $Arguments -PassThru
    if (-not $p.WaitForExit($TimeoutSec * 1000)) {
        try { $p.Kill() } catch { }
        Write-Host "TIMEOUT  $Path $Arguments did not finish within $TimeoutSec s" -ForegroundColor Red
        return -1
    }
    return $p.ExitCode
}
function Show-AppLogs {
    # Print the app's own logs so a failure in CI explains itself.
    foreach ($f in @('launcher.log', 'startup-error.log')) {
        $p = Join-Path $dataRoot $f
        if (Test-Path $p) { Write-Host "----- $f -----"; Get-Content $p | Select-Object -Last 40 | ForEach-Object { Write-Host $_ } }
    }
}

$work = Join-Path ([IO.Path]::GetTempPath()) ('smtpmig-package-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path $work | Out-Null
# Isolated per-user data folder, and no dialogs that would block an unattended run.
$env:LOCALAPPDATA = Join-Path $work 'localappdata'
New-Item -ItemType Directory -Path $env:LOCALAPPDATA | Out-Null
$env:SMTPMIGRATION_NO_DIALOGS = '1'
$dataRoot = Join-Path $env:LOCALAPPDATA 'SmtpMigrationUtility'

try {
    # 1. Version resource
    $info = [Diagnostics.FileVersionInfo]::GetVersionInfo($Exe)
    Check ($info.ProductName -ceq 'SMTP Migration Utility') "product name is 'SMTP Migration Utility' (got '$($info.ProductName)')"
    Check ($info.FileVersion -ceq $Version) "file version is $Version (got '$($info.FileVersion)')"
    if (-not ('IconCount' -as [type])) {
        Add-Type -TypeDefinition 'using System; using System.Runtime.InteropServices; public static class IconCount { [DllImport("shell32.dll", CharSet = CharSet.Unicode)] public static extern uint ExtractIconEx(string file, int index, IntPtr[] large, IntPtr[] small, uint count); }'
    }
    $icons = [IconCount]::ExtractIconEx($Exe, -1, $null, $null, 0)
    Check ($icons -ge 1) "executable has an embedded icon (found $icons)"
    if ($Signed) {
        $sig = Get-AuthenticodeSignature -FilePath $Exe
        Check ($sig.Status -eq 'Valid' -and $sig.TimeStamperCertificate) "executable is validly signed and timestamped ($($sig.Status))"
    }

    # 2. Extract
    $extract = Join-Path $work 'extract'
    $code = Invoke-Exe $Exe "--extract-scripts `"$extract`""
    Check ($code -eq 0) "--extract-scripts exits 0 (got $code)"
    $src = Join-Path $root 'src\app'
    $expected = @(Get-ChildItem -LiteralPath $src -Recurse -File | ForEach-Object { $_.FullName.Substring($src.Length + 1) } | Sort-Object)
    $actual = @(Get-ChildItem -LiteralPath $extract -Recurse -File | ForEach-Object { $_.FullName.Substring($extract.Length + 1) } | Sort-Object)
    Check ((@(Compare-Object $expected $actual)).Count -eq 0) "extracted file list matches src\app ($($actual.Count) files)"
    $same = 0
    foreach ($f in $expected) { if ((Test-Path (Join-Path $extract $f)) -and (Get-Sha (Join-Path $src $f)) -eq (Get-Sha (Join-Path $extract $f))) { $same++ } }
    Check ($same -eq $expected.Count) "extracted bytes match the source ($same of $($expected.Count))"

    # 3. Smoke test through the launcher (real window, demo data)
    $result = Join-Path $work 'smoke.txt'
    $shotArgs = ''
    if ($ScreenshotDir) { $shotArgs = " --screenshots `"$ScreenshotDir`"" }
    $code = Invoke-Exe $Exe "--smoke-test `"$result`"$shotArgs" 240
    $text = $(if (Test-Path $result) { Get-Content $result -Raw } else { '(no result file)' })
    Write-Host $text
    Check ($code -eq 0 -and $text.StartsWith('SMOKE PASS')) "smoke test through the launcher passed (exit $code)"
    if (-not $text.StartsWith('SMOKE PASS')) { Show-AppLogs }
    Check (@(Get-ChildItem (Join-Path $dataRoot 'app') -Directory | Where-Object { $_.Name -like "$Version-*" }).Count -eq 1) 'the app was unpacked once into the per-user folder'
    Check (Test-Path (Join-Path $dataRoot "update\healthy-$Version.txt")) 'the window reported healthy'
    if ($ScreenshotDir) {
        foreach ($png in @('hero.png', 'connect.png', 'update-notice.png', 'settings-dark.png', 'settings-light.png', 'migrate-dark.png', 'narrow.png', 'help-guide.png', 'how-to-fix.png', 'confirm-changes.png', 'fit-1280x768.png', 'fit-1280x768-settings.png')) {
            $p = Join-Path $ScreenshotDir $png
            Check ((Test-Path $p) -and (Get-Item $p).Length -gt 10KB) "screenshot $png was rendered"
        }
    }

    # 4. Update install
    if ($NextExe) {
        $NextExe = (Resolve-Path $NextExe).Path
        $installDir = Join-Path $work 'My Apps'
        New-Item -ItemType Directory -Path $installDir | Out-Null
        $target = Join-Path $installDir 'SmtpMigrationUtility.exe'
        Copy-Item $Exe $target
        $staged = Join-Path $work 'staged\SmtpMigrationUtility-next.exe'
        New-Item -ItemType Directory -Path (Split-Path $staged) | Out-Null
        Copy-Item $NextExe $staged
        $before = Get-Sha $target

        $code = Invoke-Exe $target "--install-update --staged `"$staged`" --sha256 $('0' * 64) --version $NextVersion --target `"$target`""
        Check ($code -eq 1) "a wrong digest is refused (exit $code)"
        Check ((Get-Sha $target) -eq $before) 'the installed app is unchanged after a refused update'

        $wrongVersion = Invoke-Exe $target "--install-update --staged `"$staged`" --sha256 $(Get-Sha $staged) --version 9.9.9 --target `"$target`""
        Check ($wrongVersion -eq 1 -and (Get-Sha $target) -eq $before) 'a download with the wrong version is refused'

        $code = Invoke-Exe $target "--install-update --staged `"$staged`" --sha256 $(Get-Sha $staged) --version $NextVersion --target `"$target`"" 200
        Check ($code -eq 0) "the verified update installs (exit $code)"
        Check ([Diagnostics.FileVersionInfo]::GetVersionInfo($target).FileVersion -eq $NextVersion) "the app is now $NextVersion"
        Check (Test-Path (Join-Path $dataRoot "update\healthy-$NextVersion.txt")) 'the new version opened its window'
        $rollback = @(Get-ChildItem (Join-Path $dataRoot 'rollback') -Filter '*.exe' -ErrorAction SilentlyContinue)
        Check ($rollback.Count -eq 1 -and (Get-Sha $rollback[0].FullName) -eq $before) 'exactly one previous version is kept for recovery'
        Check (@(Get-ChildItem $installDir).Count -le 2) 'no clutter is left beside the app (at most the .old copy the new app removes)'
        Start-Sleep -Seconds 8
        Check (-not (Test-Path ($target + '.old'))) 'the new app removed the .old copy once the helper exited'
    }
}
catch {
    $failures.Add("unexpected error: $($_.Exception.Message)")
    Write-Host "ERROR  $($_.Exception.Message)" -ForegroundColor Red
    Show-AppLogs
}
finally {
    # Close any copy of the app this test started.
    Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" -ErrorAction SilentlyContinue | Where-Object { $_.CommandLine -like "*$work*" } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
    Get-Process SmtpMigrationUtility -ErrorAction SilentlyContinue | Where-Object { $_.Path -like "$work*" } | Stop-Process -Force -ErrorAction SilentlyContinue
}

if ($failures.Count) {
    Write-Host "`n$($failures.Count) package check(s) failed:" -ForegroundColor Red
    $failures | ForEach-Object { Write-Host "  - $_" -ForegroundColor Red }
    exit 1
}
Write-Host "`nAll package checks passed." -ForegroundColor Green
