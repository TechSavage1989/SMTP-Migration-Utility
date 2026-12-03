# -----------------------------------------------------------------------------
# Batches: the files "Save batch files" writes, the list kept beside them
# (Batches.json) and what has happened to each batch. Files only: nothing here
# touches a directory.
# -----------------------------------------------------------------------------

function Read-MigBatchSet {
    param([Parameter(Mandatory = $true)][string]$SetPath)
    $doc = Get-Content -LiteralPath $SetPath -Raw -ErrorAction Stop | ConvertFrom-Json
    $set = @{ Created = [string](Get-MigProp $doc 'Created'); Settings = @{}; Batches = (New-Object System.Collections.ArrayList) }
    $settings = Get-MigProp $doc 'Settings'
    if ($settings) { foreach ($p in $settings.PSObject.Properties) { $set.Settings[$p.Name] = $p.Value } }
    foreach ($b in @(Get-MigProp $doc 'Batches')) {
        if (-not $b) { continue }
        $runs = @(@(Get-MigProp $b 'Runs') | Where-Object { $_ } | ForEach-Object { [string]$_ })
        [void]$set.Batches.Add(@{
                Name     = [string](Get-MigProp $b 'Name')
                File     = [string](Get-MigProp $b 'File')
                Accounts = [int](Get-MigProp $b 'Accounts')
                Mark     = [string](Get-MigProp $b 'Mark')
                RetryOf  = [string](Get-MigProp $b 'RetryOf')
                Runs     = $runs
            })
    }
    return $set
}

function Save-MigBatchSet {
    param([Parameter(Mandatory = $true)]$Set, [Parameter(Mandatory = $true)][string]$SetPath)
    $batches = @($Set.Batches | ForEach-Object {
            New-Object PSObject -Property @{ Name = $_.Name; File = $_.File; Accounts = $_.Accounts; Mark = $_.Mark; RetryOf = $_.RetryOf; Runs = @($_.Runs) }
        })
    $doc = New-Object PSObject -Property @{ Created = $Set.Created; Settings = (New-Object PSObject -Property $Set.Settings); Batches = $batches }
    $tmp = $SetPath + '.tmp'
    [System.IO.File]::WriteAllText($tmp, ($doc | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding($false)))
    if (Test-Path -LiteralPath $SetPath) { Remove-Item -LiteralPath $SetPath -Force }
    Move-Item -LiteralPath $tmp -Destination $SetPath -Force
}

function Get-MigBatchEntry {
    param($Set, [string]$Name)
    $hit = @($Set.Batches | Where-Object { $_.Name -eq $Name })
    if ($hit.Count -eq 0) { throw "There is no batch called '$Name' in this list." }
    return $hit[0]
}

function Save-SmtpMigrationBatchSet {
    <#
    .SYNOPSIS
        Writes Batches.json beside freshly saved batch files: what the batches are for (domains and
        options of the check they came from) and one entry per file. Returns the path of the list.
    #>
    param([Parameter(Mandatory = $true)]$Preflight, [Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$Files, [Parameter(Mandatory = $true)][string]$OutputFolder)
    $settings = @{}
    $from = Get-MigProp $Preflight 'Settings'
    foreach ($n in @('Directory', 'Change', 'OldDomain', 'NewDomain', 'UpdateUpn', 'UpnMode', 'RoutingDomain', 'NewLocalPart', 'Mode')) {
        $v = Get-MigProp $from $n
        if ($null -ne $v) { $settings[$n] = $v }
    }
    $set = @{ Created = (Get-Date).ToUniversalTime().ToString('o'); Settings = $settings; Batches = (New-Object System.Collections.ArrayList) }
    foreach ($f in @($Files)) {
        if (-not $f) { continue }
        $count = @(Import-Csv -LiteralPath $f).Count
        [void]$set.Batches.Add(@{ Name = [System.IO.Path]::GetFileNameWithoutExtension($f); File = (Split-Path -Leaf $f); Accounts = $count; Mark = ''; RetryOf = ''; Runs = @() })
    }
    $path = Join-Path $OutputFolder 'Batches.json'
    Save-MigBatchSet -Set $set -SetPath $path
    return $path
}

function Get-SmtpMigrationBatchSettings {
    <#
    .SYNOPSIS
        The domains and options a set of batches was saved with (a hashtable). Reads the file only.
    #>
    param([Parameter(Mandatory = $true)][string]$SetPath)
    return (Read-MigBatchSet -SetPath $SetPath).Settings
}

function Get-SmtpMigrationBatchSets {
    <#
    .SYNOPSIS
        The saved sets of batches under the reports folder, newest first. Reads files only.
    .OUTPUTS
        SetPath, Folder, When, OldDomain, NewDomain, Count, Accounts, Label.
    #>
    param([string]$Root, [int]$Max = 40)
    if (-not $Root -or -not (Test-Path -LiteralPath $Root)) { return }
    $found = @(Get-ChildItem -LiteralPath $Root -ErrorAction SilentlyContinue | Where-Object { $_.PSIsContainer } | ForEach-Object {
            $file = Join-Path (Join-Path $_.FullName 'Batches') 'Batches.json'
            if (Test-Path -LiteralPath $file) { Get-Item -LiteralPath $file }
        } | Sort-Object LastWriteTime -Descending | Select-Object -First $Max)
    # Newest by when the set was made, not by when a mark was last changed.
    $rows = foreach ($file in $found) {
        try { $set = Read-MigBatchSet -SetPath $file.FullName } catch { continue }
        $made = [datetime]::MinValue
        if (-not [datetime]::TryParse($set.Created, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::RoundtripKind, [ref]$made)) { $made = $file.CreationTimeUtc }
        $accounts = 0; foreach ($b in $set.Batches) { if (-not $b.RetryOf) { $accounts += [int]$b.Accounts } }
        $old = [string]$set.Settings['OldDomain']; $new = [string]$set.Settings['NewDomain']
        $when = $made.ToLocalTime().ToString('g')
        [pscustomobject]@{
            SetPath   = $file.FullName
            Folder    = (Split-Path -Leaf (Split-Path -Parent (Split-Path -Parent $file.FullName)))
            When      = $when
            Made      = $made
            OldDomain = $old
            NewDomain = $new
            Count     = $set.Batches.Count
            Accounts  = $accounts
            Label     = "$when   $old to $new   $($set.Batches.Count) batch(es), $accounts account(s)$(if ([string]$set.Settings['Mode'] -match '(?i)demo') { '   DEMO' })"
        }
    }
    @($rows | Sort-Object Made -Descending)
}

function Get-MigBatchRunState {
    # What happened in one run folder: Checked, Applied, Partly failed, Failed or Undone.
    param([string]$RunFolder)
    $r = @{ State = 'Run deleted'; When = ''; Changed = 0; Failed = 0; BackupPath = '' }
    if (-not $RunFolder -or -not (Test-Path -LiteralPath $RunFolder)) { return $r }
    $backup = Join-Path $RunFolder 'PreChange-Backup.json'
    if (Test-Path -LiteralPath $backup) { $r.BackupPath = $backup; $r.When = (Get-Item -LiteralPath $backup).LastWriteTime.ToString('g') }
    $r.State = 'Checked'
    $results = Join-Path $RunFolder 'PostChange-Results.csv'
    if (Test-Path -LiteralPath $results) {
        $rows = @()
        try { $rows = @(Import-Csv -LiteralPath $results) } catch { $rows = @() }
        $r.Changed = @($rows | Where-Object { $_.Result -eq 'SUCCESS' }).Count
        $r.Failed = $rows.Count - $r.Changed
        $r.When = (Get-Item -LiteralPath $results).LastWriteTime.ToString('g')
        $r.State = $(if ($r.Failed -gt 0 -and $r.Changed -eq 0) { 'Failed' } elseif ($r.Failed -gt 0) { 'Partly failed' } else { 'Applied' })
    }
    $undo = @(Get-ChildItem -LiteralPath $RunFolder -Filter 'Rollback-Results-*.csv' -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1)
    if ($undo.Count) { $r.State = 'Undone'; $r.When = $undo[0].LastWriteTime.ToString('g') }
    return $r
}

function Get-SmtpMigrationBatches {
    <#
    .SYNOPSIS
        Every batch of one set with what has happened to it. Reads files only.
    .OUTPUTS
        Name, Accounts, Status, When, Changed, Failed, Run, BackupPath, File, FileExists, Mark,
        RetryOf, Pending (still to run) and CanRetry (its last run left failures).
    #>
    param([Parameter(Mandatory = $true)][string]$SetPath)
    $set = Read-MigBatchSet -SetPath $SetPath
    $folder = Split-Path -Parent $SetPath
    $root = Split-Path -Parent (Split-Path -Parent $folder)
    foreach ($b in $set.Batches) {
        $file = Join-Path $folder $b.File
        $exists = Test-Path -LiteralPath $file
        $runName = ''; $run = $null
        if (@($b.Runs).Count) { $runName = [string]@($b.Runs)[-1]; $run = Get-MigBatchRunState -RunFolder (Join-Path $root $runName) }
        $status = 'Not run'
        if ($run) { $status = $run.State }
        elseif (-not $exists) { $status = 'File deleted' }
        $applied = (@('Applied', 'Partly failed', 'Failed', 'Undone') -contains $status)
        if ($b.Mark -eq 'Skipped' -and -not $applied) { $status = 'Skipped' }
        elseif ($b.Mark -eq 'Done' -and -not $applied) { $status = 'Done (marked by you)' }
        [pscustomobject]@{
            Name       = $b.Name
            Accounts   = $b.Accounts
            Status     = $status
            When       = $(if ($run) { $run.When } else { '' })
            Changed    = $(if ($run -and $applied) { [string]$run.Changed } else { '' })
            Failed     = $(if ($run -and $applied -and $run.Failed) { [string]$run.Failed } else { '' })
            Run        = $runName
            BackupPath = $(if ($run) { $run.BackupPath } else { '' })
            File       = $file
            FileExists = $exists
            Mark       = $b.Mark
            RetryOf    = $b.RetryOf
            Pending    = ($exists -and (@('Not run', 'Checked', 'Run deleted') -contains $status))
            CanRetry   = (@('Partly failed', 'Failed') -contains $status)
        }
    }
}

function Get-SmtpMigrationBatchProgress {
    <#
    .SYNOPSIS
        One line of progress across a set of batches, plus the numbers behind it.
    #>
    param([AllowEmptyCollection()][AllowNull()][object[]]$Batches)
    $all = @($Batches | Where-Object { $_ })
    $done = @($all | Where-Object { @('Applied', 'Done (marked by you)') -contains $_.Status })
    $failed = @($all | Where-Object { @('Partly failed', 'Failed') -contains $_.Status })
    $skipped = @($all | Where-Object { $_.Status -eq 'Skipped' })
    $undone = @($all | Where-Object { $_.Status -eq 'Undone' })
    $pending = @($all | Where-Object { $_.Pending })
    $changed = 0; foreach ($b in $all) { if ($b.Changed -and $b.Status -ne 'Undone') { $changed += [int]$b.Changed } }
    $accounts = 0; foreach ($b in $all) { if (-not $b.RetryOf) { $accounts += [int]$b.Accounts } }
    $text = "$($done.Count) of $($all.Count) batch(es) done, $($pending.Count) still to run"
    if ($failed.Count) { $text += ", $($failed.Count) with failures" }
    if ($skipped.Count) { $text += ", $($skipped.Count) skipped" }
    if ($undone.Count) { $text += ", $($undone.Count) undone" }
    $text += ". $changed of $accounts account(s) changed."
    [pscustomobject]@{ Total = $all.Count; Done = $done.Count; Pending = $pending.Count; Failed = $failed.Count; Skipped = $skipped.Count; Undone = $undone.Count; Accounts = $accounts; Changed = $changed; Text = $text }
}

function Set-SmtpMigrationBatchMark {
    <#
    .SYNOPSIS
        Marks a batch as done or skipped by hand, or clears the mark. A mark never hides what the
        app itself recorded: a batch that was applied here stays "Applied".
    #>
    param([Parameter(Mandatory = $true)][string]$SetPath, [Parameter(Mandatory = $true)][string]$Name, [ValidateSet('', 'Done', 'Skipped')][string]$Mark = '')
    $set = Read-MigBatchSet -SetPath $SetPath
    (Get-MigBatchEntry $set $Name).Mark = $Mark
    Save-MigBatchSet -Set $set -SetPath $SetPath
}

function Add-SmtpMigrationBatchRun {
    <#
    .SYNOPSIS
        Notes that a batch was checked in a run folder, so its status, results and undo can be
        found again. The folder is the run's folder name under the reports folder.
    #>
    param([Parameter(Mandatory = $true)][string]$SetPath, [Parameter(Mandatory = $true)][string]$Name, [Parameter(Mandatory = $true)][string]$RunFolder)
    $set = Read-MigBatchSet -SetPath $SetPath
    $entry = Get-MigBatchEntry $set $Name
    $leaf = Split-Path -Leaf $RunFolder
    $entry.Runs = @(@($entry.Runs | Where-Object { $_ -ne $leaf }) + $leaf)
    Save-MigBatchSet -Set $set -SetPath $SetPath
}

function New-SmtpMigrationBatchRetry {
    <#
    .SYNOPSIS
        Makes a new batch file with only the accounts that failed in a batch's last run, and adds
        it to the list. Returns the new batch's name. Nothing is changed in a directory.
    #>
    param([Parameter(Mandatory = $true)][string]$SetPath, [Parameter(Mandatory = $true)][string]$Name)
    $set = Read-MigBatchSet -SetPath $SetPath
    $entry = Get-MigBatchEntry $set $Name
    if (@($entry.Runs).Count -eq 0) { throw "Batch '$Name' has not been run yet." }
    $folder = Split-Path -Parent $SetPath
    $root = Split-Path -Parent (Split-Path -Parent $folder)
    $results = Join-Path (Join-Path $root ([string]@($entry.Runs)[-1])) 'PostChange-Results.csv'
    if (-not (Test-Path -LiteralPath $results)) { throw "Batch '$Name' has not been applied, so there are no failures to run again." }
    $failed = @(Import-Csv -LiteralPath $results | Where-Object { $_.Result -ne 'SUCCESS' })
    if ($failed.Count -eq 0) { throw "Every account of batch '$Name' succeeded. There is nothing to run again." }
    $n = 1
    do { $n++; $newName = "$Name-retry$(if ($n -gt 2) { $n - 1 })" } while (@($set.Batches | Where-Object { $_.Name -eq $newName }).Count)
    $rows = @($failed | ForEach-Object {
            $address = [string](Get-MigProp $_ 'OldPrimarySMTP')
            if (-not $address) { $address = [string](Get-MigProp $_ 'InputIdentifier') }
            [pscustomobject]@{ EmailAddress = $address; Name = [string](Get-MigProp $_ 'Name'); ObjectType = [string](Get-MigProp $_ 'ObjectType'); FailedBefore = [string](Get-MigProp $_ 'Error') }
        } | Where-Object { $_.EmailAddress })
    if ($rows.Count -eq 0) { throw "The failed accounts of batch '$Name' have no address to look them up by." }
    $rows | Export-Csv -LiteralPath (Join-Path $folder "$newName.csv") -NoTypeInformation -Encoding UTF8
    [void]$set.Batches.Add(@{ Name = $newName; File = "$newName.csv"; Accounts = $rows.Count; Mark = ''; RetryOf = $Name; Runs = @() })
    Save-MigBatchSet -Set $set -SetPath $SetPath
    return $newName
}

function Remove-SmtpMigrationBatchFile {
    <#
    .SYNOPSIS
        Deletes one batch's CSV file (to the Recycle Bin unless -Permanent). A batch that was never
        run leaves the list too; one that was run stays listed with its history. Runs and their
        backups are not touched.
    #>
    param([Parameter(Mandatory = $true)][string]$SetPath, [Parameter(Mandatory = $true)][string]$Name, [switch]$Permanent)
    $set = Read-MigBatchSet -SetPath $SetPath
    $entry = Get-MigBatchEntry $set $Name
    if ($entry.File -match '[\\/:*?"<>|]' -or $entry.File -notmatch '\.csv$') { throw 'This is not a batch file.' }
    $file = Join-Path (Split-Path -Parent $SetPath) $entry.File
    if (Test-Path -LiteralPath $file) {
        if ($Permanent) { Remove-Item -LiteralPath $file -Force -ErrorAction Stop }
        else {
            Add-Type -AssemblyName Microsoft.VisualBasic
            [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($file, [Microsoft.VisualBasic.FileIO.UIOption]::OnlyErrorDialogs, [Microsoft.VisualBasic.FileIO.RecycleOption]::SendToRecycleBin)
        }
    }
    if (@($entry.Runs).Count -eq 0) { $set.Batches.Remove($entry) }
    Save-MigBatchSet -Set $set -SetPath $SetPath
}
