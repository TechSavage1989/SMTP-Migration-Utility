#Requires -Version 3.0
<#
.SYNOPSIS
    Moves AD user and group primary SMTP addresses from an old domain to a new
    domain, keeping every existing address. Command-line front-end.

.DESCRIPTION
    Designed for on-premises Active Directory synchronized to Microsoft 365 by
    Microsoft Entra Connect Sync.

    For each target whose CURRENT primary uses the old domain:
      * every existing proxy address is kept (the old primary becomes a lowercase smtp: alias)
      * every old-domain alias gets a matching new-domain alias
      * the new-domain address becomes the uppercase SMTP: primary and the mail attribute
      * optionally, the UPN moves to the new domain

    Safety: preflight first (nothing is changed), a JSON + CSV backup and a plan are
    written, you must type APPLY, every object is re-checked right before it is
    written and verified right after, and -RollbackFrom restores from the backup.

    Run with no parameters for the original interactive prompts, or pass
    parameters for a repeatable, scriptable run.

.PARAMETER OldDomain
    Domain to move away from. Prompted if omitted.
.PARAMETER NewDomain
    Domain to move to. Prompted if omitted.
.PARAMETER CsvPath
    CSV with any of the columns Username, LogonName, GroupName, EmailAddress.
.PARAMETER Identity
    One or more identifiers instead of a CSV (user/group names or email addresses).
.PARAMETER UpdateUpn
    Also move users' UPNs to the new domain. Prompted if omitted in interactive mode.
.PARAMETER UpnMode
    SmtpPrefix (default): new UPN = new primary SMTP address (local part of the email).
    KeepUpnPrefix: keep the user's current UPN prefix, change only the suffix.
.PARAMETER OutputFolder
    Parent folder for run output. Default: Documents\SMTP-Migration.
.PARAMETER Server
    Domain controller to use for every read and write. Default: a discovered writable DC.
.PARAMETER ConflictServer
    Where duplicate-address checks run, for example a global catalog "gc.contoso.com:3268".
.PARAMETER ConflictSearchBase
    Search base for duplicate checks (for example the forest root DN when using a GC).
.PARAMETER PreflightOnly
    Stop after writing the plan and backup. Nothing is changed.
.PARAMETER RollbackFrom
    Path to a PreChange-Backup.json from an earlier run. Shows what would be restored and asks for ROLLBACK.
.PARAMETER Credential
    Alternate credentials for Active Directory (Get-Credential).
.PARAMETER Directory
    AD (default; on-premises and synced objects) or EXO (cloud-only Exchange Online objects).
.PARAMETER Change
    Smtp (default; email addresses), UpnOnly (sign-in name suffix only), or the hybrid
    mail routing changes (AD only, need -RoutingDomain except ClearTargetAddress):
    RoutingAddress (add alias@tenant.mail.onmicrosoft.com), TargetAddress (point mail for
    accounts without an on-premises mailbox to Microsoft 365), ClearTargetAddress (remove a
    wrong *.onmicrosoft.com targetAddress from accounts that still have an on-premises mailbox).
.PARAMETER RoutingDomain
    The tenant routing domain, for example contoso.mail.onmicrosoft.com.
.PARAMETER NewLocalPart
    Current (default; keep the part before @) or Username (use the logon name, e.g. jsmith@new).
.PARAMETER Report
    Run a read-only report instead of a migration and save it as CSV: AdMailAccounts, AdGroupMembers,
    NameLookup (with -Identity), Mailboxes, Groups, Delegations, Environment, SyncStatus, MailboxMoves.
.PARAMETER ReportSource
    For Exchange reports: EXO (default) or OnPrem (needs -ExchangeServer).
.PARAMETER ExchangeServer
    On-premises Exchange server for OnPrem reports, mailbox conversions and their undo.
.PARAMETER FindAll
    Instead of a CSV, take every account on the old domain (optionally -SearchBase OU DN and/or -MemberOfGroup).
.PARAMETER UpnLookupSuffix
    Extra lookup: try Username@<suffix> as an exact UPN when resolving names.
.PARAMETER ConnectExchangeOnline
    Also sign in to Exchange Online, so AD checks include clashes with cloud-only objects.
.PARAMETER First
    Pilot / batch: change only the first N READY accounts.
.PARAMETER DemoMode
    Use a built-in sample directory instead of Active Directory. Nothing real is touched.

.EXAMPLE
    .\Start-SmtpMigration.ps1
    Interactive, like the original script.

.EXAMPLE
    .\Start-SmtpMigration.ps1 -OldDomain old.example.com -NewDomain new.example.gov -CsvPath C:\Import\AccountsToChange.csv -PreflightOnly

.EXAMPLE
    .\Start-SmtpMigration.ps1 -RollbackFrom "$env:USERPROFILE\Documents\SMTP-Migration\Run-20261203-101500\PreChange-Backup.json"

.EXAMPLE
    .\Start-SmtpMigration.ps1 -DemoMode

.EXAMPLE
    .\Start-SmtpMigration.ps1 -Change TargetAddress -RoutingDomain contoso.mail.onmicrosoft.com -Identity shared1@contoso.com -PreflightOnly

.EXAMPLE
    .\Start-SmtpMigration.ps1 -Report Environment -ReportSource OnPrem -ExchangeServer exch01.corp.local -OldDomain old.example.com -NewDomain new.example.org
#>
[CmdletBinding()]
param(
    [string]$OldDomain,
    [string]$NewDomain,
    [string]$CsvPath,
    [string[]]$Identity,
    [switch]$UpdateUpn,
    [ValidateSet('SmtpPrefix', 'KeepUpnPrefix')][string]$UpnMode = 'SmtpPrefix',
    [string]$OutputFolder,
    [string]$Server,
    [string]$ConflictServer,
    [string]$ConflictSearchBase,
    [System.Management.Automation.PSCredential]$Credential,
    [ValidateSet('AD', 'EXO')][string]$Directory = 'AD',
    [ValidateSet('Smtp', 'UpnOnly', 'RoutingAddress', 'TargetAddress', 'ClearTargetAddress')][string]$Change = 'Smtp',
    [string]$RoutingDomain,
    [ValidateSet('Current', 'Username')][string]$NewLocalPart = 'Current',
    [ValidateSet('AdMailAccounts', 'AdGroupMembers', 'NameLookup', 'Mailboxes', 'Groups', 'Delegations', 'Environment', 'SyncStatus', 'MailboxMoves')][string]$Report,
    [ValidateSet('EXO', 'OnPrem')][string]$ReportSource = 'EXO',
    [string]$ExchangeServer,
    [switch]$FindAll,
    [string]$SearchBase,
    [string]$MemberOfGroup,
    [string]$UpnLookupSuffix,
    [switch]$ConnectExchangeOnline,
    [ValidateSet('O365Default', 'O365USGovGCCHigh', 'O365USGovDoD', 'O365China')][string]$ExchangeEnvironment = 'O365Default',
    [int]$First,
    [switch]$PreflightOnly,
    [string]$RollbackFrom,
    [switch]$DemoMode
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$DefaultOldDomain = $(if ($DemoMode) { 'old.example.com' } else { '' })
$DefaultNewDomain = $(if ($DemoMode) { 'new.example.gov' } else { '' })
$DefaultCsvPath = 'C:\Import\AccountsToChange.csv'

Import-Module (Join-Path $PSScriptRoot 'SmtpMigration\SmtpMigration.psd1') -Force
if ($DemoMode) { . (Join-Path $PSScriptRoot 'Samples\DemoDirectory.ps1') }

# -----------------------------------------------------------------------------
# Console helpers
# -----------------------------------------------------------------------------

function Read-ValueWithDefault {
    param([string]$Prompt, [string]$Default)
    $value = if ($Default) { Read-Host "$Prompt [$Default]" } else { Read-Host $Prompt }
    if ([string]::IsNullOrWhiteSpace($value)) { return $Default }
    return $value.Trim()
}

function Read-YesNo {
    param([string]$Prompt, [bool]$Default = $false)
    $suffix = if ($Default) { '[Y/n]' } else { '[y/N]' }
    while ($true) {
        $response = ([string](Read-Host "$Prompt $suffix")).Trim().ToUpperInvariant()
        if (-not $response) { return $Default }
        if ($response -eq 'Y' -or $response -eq 'YES') { return $true }
        if ($response -eq 'N' -or $response -eq 'NO') { return $false }
        Write-Host 'Please enter Y or N.' -ForegroundColor Yellow
    }
}

function Read-Domain {
    param([string]$Prompt, [string]$Default)
    while ($true) {
        $raw = Read-ValueWithDefault -Prompt $Prompt -Default $Default
        try { return (ConvertTo-SmtpMigrationDomain -Domain $raw) }
        catch { Write-Host $_.Exception.Message -ForegroundColor Yellow }
    }
}

function Select-InputCsv {
    param([string]$DefaultPath)
    try {
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
        $dialog = New-Object System.Windows.Forms.OpenFileDialog
        $dialog.Title = 'Select CSV (Username, LogonName, GroupName, or EmailAddress)'
        $dialog.Filter = 'CSV Files (*.csv)|*.csv|All Files (*.*)|*.*'
        $dir = [System.IO.Path]::GetDirectoryName($DefaultPath)
        if ($dir -and (Test-Path -LiteralPath $dir)) { $dialog.InitialDirectory = $dir }
        $dialog.FileName = [System.IO.Path]::GetFileName($DefaultPath)
        if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { return $dialog.FileName }
        return $null
    }
    catch {
        Write-Warning 'The graphical file picker is unavailable.'
        $manual = Read-Host 'Enter the full CSV path (blank to type identifiers instead)'
        if ([string]::IsNullOrWhiteSpace($manual)) { return $null }
        return $manual.Trim().Trim('"')
    }
}

function Read-IdentifierList {
    Write-Host 'Enter user names, group names or email addresses, one per line. Enter a blank line to finish.' -ForegroundColor Cyan
    $items = New-Object System.Collections.Generic.List[string]
    while ($true) {
        $line = Read-Host 'Identifier'
        if ([string]::IsNullOrWhiteSpace($line)) { break }
        $items.Add($line.Trim())
    }
    return $items.ToArray()
}

function Write-Banner {
    param([string]$Title)
    Write-Host ''
    Write-Host '=============================================================' -ForegroundColor Magenta
    Write-Host " $Title" -ForegroundColor Cyan
    Write-Host '=============================================================' -ForegroundColor Magenta
}

$progress = {
    param($Index, $Total, $Text)
    $percent = if ($Total -gt 0) { [int](($Index / [double]$Total) * 100) } else { 100 }
    Write-Progress -Activity 'SMTP migration' -Status "$Index/$Total  $Text" -PercentComplete $percent
}

$interactive = [Environment]::UserInteractive -and -not ([Environment]::GetCommandLineArgs() -contains '-NonInteractive')

# -----------------------------------------------------------------------------
# Connect
# -----------------------------------------------------------------------------

$routingChange = @('RoutingAddress', 'TargetAddress', 'ClearTargetAddress') -contains $Change
$adReport = $Report -and (@('AdMailAccounts', 'AdGroupMembers', 'NameLookup') -contains $Report)
$needAd = (-not $Report) -or $adReport
if ($Report -and -not $adReport -and $ReportSource -eq 'EXO') { $ConnectExchangeOnline = $true }

try {
    $connection = $null
    if ($DemoMode) {
        $connection = Connect-SmtpMigrationDemo
        Write-Host 'DEMO MODE: using a built-in sample directory. Active Directory is not touched.' -ForegroundColor Yellow
    }
    elseif ($needAd) {
        $connection = Connect-SmtpMigrationDirectory -Server $Server -Credential $Credential -ConflictServer $ConflictServer -ConflictSearchBase $ConflictSearchBase
    }
    if ($ExchangeServer -and -not $DemoMode) {
        $onprem = Connect-SmtpMigrationExchangeServer -Server $ExchangeServer -Credential $Credential
        Write-Host "Exchange server: connected to $($onprem.Server) ($($onprem.Organization))." -ForegroundColor Cyan
    }
    if ($ConnectExchangeOnline -or $Directory -eq 'EXO') {
        if ($DemoMode) { $cloud = Connect-SmtpMigrationDemoCloud }
        else { $cloud = Connect-SmtpMigrationExchangeOnline -Environment $ExchangeEnvironment }
        Write-Host "Exchange Online: connected to $($cloud.Organization)." -ForegroundColor Cyan
    }
}
catch {
    Write-Host $_.Exception.Message -ForegroundColor Red
    exit 1
}

if ($connection) { Write-Host "Using domain controller: $($connection.Server)" -ForegroundColor Cyan }

# -----------------------------------------------------------------------------
# Report mode (read-only)
# -----------------------------------------------------------------------------

if ($Report) {
    try {
        $source = $(if ($adReport) { 'AD' } else { $ReportSource })
        $r = Export-SmtpMigrationReport -Report $Report -Source $source -OutputRoot $OutputFolder -OldDomain $OldDomain -NewDomain $NewDomain -SearchBase $SearchBase -Identities $Identity -IncludeStatistics -OnProgress $progress
        Write-Progress -Activity 'SMTP migration' -Completed
        Write-Host $r.Summary -ForegroundColor Cyan
        foreach ($f in $r.Files) { Write-Host "  $f" }
        exit 0
    }
    catch {
        Write-Host $_.Exception.Message -ForegroundColor Red
        exit 1
    }
}

# -----------------------------------------------------------------------------
# Rollback mode
# -----------------------------------------------------------------------------

if ($RollbackFrom) {
    Write-Banner 'Rollback preview (nothing has been changed yet)'

    try {
        $rollbackPlan = @(Get-SmtpMigrationRollbackPlan -BackupPath $RollbackFrom -OnProgress $progress)
    }
    catch {
        Write-Host $_.Exception.Message -ForegroundColor Red
        exit 1
    }
    Write-Progress -Activity 'SMTP migration' -Completed

    $rollbackPlan | Select-Object ObjectType, SamAccountName, Status, CurrentPrimarySMTP, RestorePrimarySMTP, AddressesToRemove, Note | Format-Table -Wrap -AutoSize

    $restore = @($rollbackPlan | Where-Object { $_.Status -eq 'RESTORE' })
    if ($restore.Count -eq 0) {
        Write-Host 'Nothing to restore: every object already matches the backup (or is blocked/not found).' -ForegroundColor Yellow
        exit 0
    }

    $previewCsv = Join-Path (Split-Path -Parent $RollbackFrom) ("Rollback-Preview-{0}.csv" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
    $rollbackPlan | Select-Object * -ExcludeProperty BackupProxyAddresses | Export-Csv -LiteralPath $previewCsv -NoTypeInformation -Encoding UTF8
    Write-Host "Rollback preview saved: $previewCsv"
    Write-Host ''
    Write-Host "$($restore.Count) object(s) will be restored to their backed-up proxyAddresses, mail and UPN." -ForegroundColor Yellow
    Write-Host 'Type ROLLBACK to restore them. Any other response exits without changes.' -ForegroundColor Yellow
    $answer = ([string](Read-Host 'Confirmation')).Trim()

    try {
        $rollbackResults = @(Invoke-SmtpMigrationRollback -RollbackPlan $rollbackPlan -Confirmation $answer -OnProgress $progress)
    }
    catch {
        Write-Host $_.Exception.Message -ForegroundColor Yellow
        exit 0
    }
    Write-Progress -Activity 'SMTP migration' -Completed

    foreach ($r in $rollbackResults) {
        if ($r.Result -eq 'RESTORED') { Write-Host " [ OK ] $($r.SamAccountName) restored" -ForegroundColor Green }
        else { Write-Host " [FAIL] $($r.SamAccountName): $($r.Error)" -ForegroundColor Red }
    }

    $rollbackCsv = Join-Path (Split-Path -Parent $RollbackFrom) ("Rollback-Results-{0}.csv" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
    $rollbackResults | Export-Csv -LiteralPath $rollbackCsv -NoTypeInformation -Encoding UTF8
    Write-Host "Rollback results saved: $rollbackCsv"
    Write-Host 'Run an Entra Connect delta sync afterwards if you want the restore synchronized now.'
    exit 0
}

# -----------------------------------------------------------------------------
# Settings
# -----------------------------------------------------------------------------

try {
    if ($routingChange) {
        if ($Change -ne 'ClearTargetAddress') {
            if ($RoutingDomain) { $RoutingDomain = ConvertTo-SmtpMigrationDomain $RoutingDomain } else { $RoutingDomain = Read-Domain -Prompt 'Enter the routing domain (yourtenant.mail.onmicrosoft.com)' -Default '' }
        }
        $OldDomain = ''; $NewDomain = ''
    }
    else {
        if ($OldDomain) { $OldDomain = ConvertTo-SmtpMigrationDomain $OldDomain } else { $OldDomain = Read-Domain -Prompt 'Enter old email domain' -Default $DefaultOldDomain }
        if ($NewDomain) { $NewDomain = ConvertTo-SmtpMigrationDomain $NewDomain } else { $NewDomain = Read-Domain -Prompt 'Enter new email domain' -Default $DefaultNewDomain }
    }
}
catch {
    Write-Host $_.Exception.Message -ForegroundColor Red
    exit 1
}

if (-not $routingChange -and $OldDomain -eq $NewDomain) {
    Write-Host 'Old and new domains are the same. No changes can be made.' -ForegroundColor Red
    exit 1
}

if (-not $PSBoundParameters.ContainsKey('UpdateUpn') -and $interactive -and $Change -eq 'Smtp') {
    $UpdateUpn = [switch](Read-YesNo -Prompt "Also update users' UPNs to the new domain?" -Default:$false)
    if ($UpdateUpn -and -not $PSBoundParameters.ContainsKey('UpnMode')) {
        $keep = Read-YesNo -Prompt "Keep each user's current UPN prefix (answer N to make the UPN match the new email address)?" -Default:$false
        $UpnMode = if ($keep) { 'KeepUpnPrefix' } else { 'SmtpPrefix' }
    }
}

# -----------------------------------------------------------------------------
# Targets
# -----------------------------------------------------------------------------

try {
    if ($CsvPath) {
        $targets = @(Import-SmtpMigrationTargets -CsvPath $CsvPath)
    }
    elseif ($Identity) {
        $targets = @(Import-SmtpMigrationTargets -Identity $Identity)
    }
    elseif ($FindAll) {
        $targets = @(Find-SmtpMigrationCandidates -OldDomain $OldDomain -Directory $Directory -Change $Change -SearchBase $SearchBase -MemberOfGroup $MemberOfGroup -RoutingDomain $RoutingDomain)
        Write-Host "Found $($targets.Count) account(s)." -ForegroundColor Cyan
    }
    elseif ($DemoMode -and $Directory -eq 'EXO') {
        $targets = @(Import-SmtpMigrationTargets -Identity $SmtpMigrationDemoCloudIdentifiers)
    }
    elseif ($DemoMode) {
        $targets = @(Import-SmtpMigrationTargets -Identity $SmtpMigrationDemoIdentifiers)
    }
    else {
        $useCsv = Read-YesNo -Prompt 'Import objects from a CSV file?' -Default:$true
        $picked = if ($useCsv) { Select-InputCsv -DefaultPath $DefaultCsvPath } else { $null }
        if ($picked) {
            Write-Host "Using CSV: $picked" -ForegroundColor Green
            $CsvPath = $picked
            $targets = @(Import-SmtpMigrationTargets -CsvPath $picked)
        }
        else {
            $targets = @(Import-SmtpMigrationTargets -Identity @(Read-IdentifierList))
        }
    }
}
catch {
    Write-Host $_.Exception.Message -ForegroundColor Red
    exit 1
}

if ($targets.Count -eq 0) {
    Write-Host 'No targets were provided. Exiting.' -ForegroundColor Yellow
    exit 0
}

Write-Banner 'Batch AD User/Group SMTP Primary Address Update Utility'
Write-Host " Change:           $Change" -ForegroundColor Yellow
if ($routingChange) { Write-Host " Routing domain:   $RoutingDomain" -ForegroundColor Yellow }
else {
    Write-Host " Old domain:       $OldDomain" -ForegroundColor Yellow
    Write-Host " New domain:       $NewDomain" -ForegroundColor Yellow
    Write-Host " New address uses: $(if ($NewLocalPart -eq 'Username') { 'the logon name' } else { 'the current name before @' })" -ForegroundColor Yellow
    Write-Host " Will update UPNs: $(if ($UpdateUpn) { "Yes ($UpnMode)" } else { 'No' })" -ForegroundColor Yellow
}
Write-Host " Targets:          $($targets.Count)" -ForegroundColor Yellow

# -----------------------------------------------------------------------------
# Output folder + transcript
# -----------------------------------------------------------------------------

$runFolder = New-SmtpMigrationOutputFolder -Root $OutputFolder
$transcript = Join-Path $runFolder 'Console-Transcript.txt'
try { Start-Transcript -Path $transcript -ErrorAction Stop | Out-Null } catch { $transcript = $null }

Write-Host ''
Write-Host "Output folder: $runFolder" -ForegroundColor Cyan

try {
    # -------------------------------------------------------------------------
    # Preflight
    # -------------------------------------------------------------------------

    try {
        $preflight = Invoke-SmtpMigrationPreflight -Directory $Directory -Change $Change -Targets $targets -OldDomain $OldDomain -NewDomain $NewDomain -UpdateUpn:$UpdateUpn -UpnMode $UpnMode -UpnLookupSuffix $UpnLookupSuffix -RoutingDomain $RoutingDomain -NewLocalPart $NewLocalPart -OnProgress $progress
        if ($First -gt 0) { [void](Limit-SmtpMigrationPlan -Preflight $preflight -First $First) }
    }
    catch {
        Write-Host $_.Exception.Message -ForegroundColor Red
        exit 1
    }
    Write-Progress -Activity 'SMTP migration' -Completed

    $paths = Save-SmtpMigrationPreflight -Preflight $preflight -OutputFolder $runFolder
    $summary = Get-SmtpMigrationSummary -Preflight $preflight
    $ready = @($preflight.Plan | Where-Object { $_.Status -eq 'READY' })
    $notReady = @($preflight.Plan | Where-Object { $_.Status -ne 'READY' })

    Write-Banner 'Preflight Summary'
    Write-Host " Total input rows:  $($summary.Total)"
    Write-Host " Ready to change:   $($summary.Ready)" -ForegroundColor Green
    Write-Host " Skipped:           $($summary.Skip)" -ForegroundColor Yellow
    Write-Host " Lookup errors:     $($summary.Errors)" -ForegroundColor $(if ($summary.Errors) { 'Red' } else { 'Gray' })
    Write-Host " Pre-change backup: $($paths.BackupJson)"
    Write-Host " Preflight plan:    $($paths.PlanCsv)"
    Write-Host ''

    if ($ready.Count -gt 0) {
        $ready | Select-Object ObjectType, SamAccountName, CurrentPrimarySMTP, ProposedPrimarySMTP, NewAliases, ProposedUPN | Format-Table -Wrap -AutoSize
    }
    if ($notReady.Count -gt 0) {
        Write-Host 'Skipped objects:' -ForegroundColor Yellow
        $notReady | Select-Object Status, InputIdentifier, SamAccountName, CurrentPrimarySMTP, Reason | Format-Table -Wrap -AutoSize
    }

    if ($ready.Count -eq 0) {
        Write-Host 'No objects passed preflight. No changes were made.' -ForegroundColor Yellow
        exit 0
    }

    if ($PreflightOnly) {
        Write-Host 'Preflight only: no changes were made.' -ForegroundColor Cyan
        exit 0
    }

    Write-Host 'No changes have been made yet. Review the preflight plan before continuing.' -ForegroundColor Cyan
    Write-Host "Type APPLY to change $($ready.Count) object(s). Any other response exits without changes." -ForegroundColor Yellow
    $confirmation = ([string](Read-Host 'Confirmation')).Trim()

    if ($confirmation -cne 'APPLY') {
        Write-Host 'Change cancelled. No Active Directory attributes were modified.' -ForegroundColor Yellow
        exit 0
    }

    # -------------------------------------------------------------------------
    # Apply
    # -------------------------------------------------------------------------

    $results = @(Invoke-SmtpMigrationApply -Preflight $preflight -Confirmation $confirmation -OnProgress $progress)
    Write-Progress -Activity 'SMTP migration' -Completed
    Save-SmtpMigrationResults -Results $results -Path $paths.ResultsCsv

    foreach ($r in $results) {
        if ($r.Result -eq 'SUCCESS') {
            Write-Host " [ OK ] $($r.SamAccountName): $($r.OldPrimarySMTP) -> $($r.NewPrimarySMTP)  (UPN: $($r.UPNResult))" -ForegroundColor Green
        }
        else {
            Write-Host " [FAIL] $($r.SamAccountName): $($r.Error)  Partial change: $($r.PartialChange)" -ForegroundColor Red
        }
    }

    $ok = @($results | Where-Object { $_.Result -eq 'SUCCESS' }).Count
    $failed = @($results | Where-Object { $_.Result -ne 'SUCCESS' }).Count
    $upnChanged = @($results | Where-Object { $_.UPNResult -eq 'Updated' }).Count

    Write-Banner 'Batch SMTP update complete'
    Write-Host " Changed and verified: $ok" -ForegroundColor Green
    Write-Host " UPNs updated:         $upnChanged" -ForegroundColor Green
    Write-Host " Preflight skips:      $($notReady.Count)" -ForegroundColor Yellow
    Write-Host " Failed during apply:  $failed" -ForegroundColor $(if ($failed) { 'Red' } else { 'Gray' })
    Write-Host ''
    Write-Host " Pre-change backup:    $($paths.BackupJson)"
    Write-Host " Preflight plan:       $($paths.PlanCsv)"
    Write-Host " Post-change results:  $($paths.ResultsCsv)"
    Write-Host ''
    if ($failed -gt 0) {
        Write-Host 'One or more objects failed. Review the results before running Entra Connect sync.' -ForegroundColor Yellow
    }
    Write-Host 'To undo this run:'
    Write-Host "  .\Start-SmtpMigration.ps1 -RollbackFrom `"$($paths.BackupJson)`""
    Write-Host ''
    Write-Host 'Next step on the Microsoft Entra Connect server, if you want immediate synchronization:'
    Write-Host '  Import-Module ADSync'
    Write-Host '  Start-ADSyncSyncCycle -PolicyType Delta'
}
finally {
    if ($transcript) { try { Stop-Transcript | Out-Null } catch { } }
}
