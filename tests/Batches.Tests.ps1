#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
    Batches: the list kept beside saved batch files, and each batch's status worked out from
    its run folder. Files only; nothing here touches a directory.
#>

BeforeAll {
    $root = Join-Path (Split-Path -Parent $PSScriptRoot) 'src\app'
    Get-Module SmtpMigration | Remove-Module -Force
    Import-Module (Join-Path $root 'SmtpMigration\SmtpMigration.psd1') -Force

    function New-TestPlan {
        param([int]$Ready = 5)
        $plan = @(1..$Ready | ForEach-Object {
                [pscustomobject]@{ Status = 'READY'; Name = "User $_"; ObjectType = 'User'; Directory = 'AD'; CurrentPrimarySMTP = "user$_@old.example.com"; ProposedPrimarySMTP = "user$_@new.example.org" }
            })
        $plan += [pscustomobject]@{ Status = 'SKIP'; Name = 'Skipped'; ObjectType = 'User'; Directory = 'AD'; CurrentPrimarySMTP = 'skip@old.example.com'; ProposedPrimarySMTP = '' }
        [pscustomobject]@{
            Plan     = $plan
            Settings = [pscustomobject]@{ Directory = 'AD'; Change = 'Smtp'; OldDomain = 'old.example.com'; NewDomain = 'new.example.org'; UpdateUpn = $true; UpnMode = 'KeepUpnPrefix'; RoutingDomain = ''; NewLocalPart = 'Current'; Server = 'dc.demo.local'; Mode = 'Demo' }
        }
    }
    function New-TestRun {
        # A run folder as a check leaves it; -Results adds what an apply leaves, -Undone an undo.
        param([string]$Root, [string]$Name, [string[]]$Results, [switch]$Undone)
        $dir = Join-Path $Root $Name
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $dir 'PreChange-Backup.json') -Value '{ "Kind": "Addresses", "Objects": [] }' -Encoding UTF8
        if ($Results) {
            $n = 0
            @($Results | ForEach-Object { $n++; [pscustomobject]@{ Name = "User $n"; ObjectType = 'User'; OldPrimarySMTP = "user$n@old.example.com"; Result = $_; Error = $(if ($_ -eq 'SUCCESS') { '' } else { 'Access denied' }) } }) |
                Export-Csv -LiteralPath (Join-Path $dir 'PostChange-Results.csv') -NoTypeInformation -Encoding UTF8
        }
        if ($Undone) { Set-Content -LiteralPath (Join-Path $dir 'Rollback-Results-20260101-000000.csv') -Value 'Name' }
        $Name
    }
}

Describe 'Saving batches' {
    BeforeEach {
        $script:root = Join-Path $TestDrive ("b-" + [guid]::NewGuid().ToString('N'))
        $script:folder = Join-Path (Join-Path $script:root 'AD-check') 'Batches'
        $script:files = @(Export-SmtpMigrationBatches -Preflight (New-TestPlan) -BatchSize 2 -OutputFolder $script:folder)
        $script:set = Join-Path $script:folder 'Batches.json'
    }

    It 'writes the files and a list beside them' {
        $script:files.Count | Should -Be 3
        Test-Path $script:set | Should -BeTrue
        $b = @(Get-SmtpMigrationBatches -SetPath $script:set)
        $b.Count | Should -Be 3
        $b[0].Name | Should -Be 'Batch-01'
        $b[0].Accounts | Should -Be 2
        $b[2].Accounts | Should -Be 1
        @($b | Where-Object { $_.Status -ne 'Not run' }).Count | Should -Be 0
        @($b | Where-Object { $_.Pending }).Count | Should -Be 3
    }
    It 'remembers the domains and options, but no server name' {
        $s = Get-SmtpMigrationBatchSettings -SetPath $script:set
        $s['OldDomain'] | Should -Be 'old.example.com'
        $s['NewDomain'] | Should -Be 'new.example.org'
        $s['UpdateUpn'] | Should -BeTrue
        $s.ContainsKey('Server') | Should -BeFalse
    }
    It 'is found under the reports folder' {
        $sets = @(Get-SmtpMigrationBatchSets -Root $script:root)
        $sets.Count | Should -Be 1
        $sets[0].SetPath | Should -Be $script:set
        $sets[0].Count | Should -Be 3
        $sets[0].Accounts | Should -Be 5
        $sets[0].Label | Should -Match 'old\.example\.com to new\.example\.org'
        $sets[0].Label | Should -Match 'DEMO'
        @(Get-SmtpMigrationBatchSets -Root (Join-Path $TestDrive 'nothing-here')).Count | Should -Be 0
    }
}

Describe 'Batch status' {
    BeforeEach {
        $script:root = Join-Path $TestDrive ("s-" + [guid]::NewGuid().ToString('N'))
        $script:folder = Join-Path (Join-Path $script:root 'AD-check') 'Batches'
        [void]@(Export-SmtpMigrationBatches -Preflight (New-TestPlan) -BatchSize 2 -OutputFolder $script:folder)
        $script:set = Join-Path $script:folder 'Batches.json'
        $script:status = { param($Name) @(Get-SmtpMigrationBatches -SetPath $script:set | Where-Object { $_.Name -eq $Name })[0] }
    }

    It 'follows the run: checked, applied, partly failed, failed, undone, run deleted' {
        Add-SmtpMigrationBatchRun -SetPath $script:set -Name 'Batch-01' -RunFolder (Join-Path $script:root (New-TestRun $script:root 'AD-run-1'))
        (& $script:status 'Batch-01').Status | Should -Be 'Checked'
        (& $script:status 'Batch-01').Pending | Should -BeTrue
        (& $script:status 'Batch-01').Run | Should -Be 'AD-run-1'
        (& $script:status 'Batch-01').BackupPath | Should -Be (Join-Path $script:root 'AD-run-1\PreChange-Backup.json')

        Add-SmtpMigrationBatchRun -SetPath $script:set -Name 'Batch-01' -RunFolder (New-TestRun $script:root 'AD-run-2' -Results 'SUCCESS', 'SUCCESS')
        $b = & $script:status 'Batch-01'
        $b.Status | Should -Be 'Applied'; $b.Changed | Should -Be '2'; $b.Failed | Should -Be ''; $b.Pending | Should -BeFalse; $b.CanRetry | Should -BeFalse

        Add-SmtpMigrationBatchRun -SetPath $script:set -Name 'Batch-02' -RunFolder (New-TestRun $script:root 'AD-run-3' -Results 'SUCCESS', 'FAILED')
        $b = & $script:status 'Batch-02'
        $b.Status | Should -Be 'Partly failed'; $b.Changed | Should -Be '1'; $b.Failed | Should -Be '1'; $b.CanRetry | Should -BeTrue

        Add-SmtpMigrationBatchRun -SetPath $script:set -Name 'Batch-03' -RunFolder (New-TestRun $script:root 'AD-run-4' -Results 'FAILED')
        (& $script:status 'Batch-03').Status | Should -Be 'Failed'

        [void](New-TestRun $script:root 'AD-run-2' -Results 'SUCCESS', 'SUCCESS' -Undone)
        (& $script:status 'Batch-01').Status | Should -Be 'Undone'

        Remove-Item -LiteralPath (Join-Path $script:root 'AD-run-4') -Recurse -Force
        $b = & $script:status 'Batch-03'
        $b.Status | Should -Be 'Run deleted'; $b.Pending | Should -BeTrue; $b.BackupPath | Should -Be ''
    }
    It 'marks a batch done or skipped, and clears the mark' {
        Set-SmtpMigrationBatchMark -SetPath $script:set -Name 'Batch-02' -Mark 'Skipped'
        $b = & $script:status 'Batch-02'
        $b.Status | Should -Be 'Skipped'; $b.Pending | Should -BeFalse
        Set-SmtpMigrationBatchMark -SetPath $script:set -Name 'Batch-02' -Mark 'Done'
        (& $script:status 'Batch-02').Status | Should -Be 'Done (marked by you)'
        Set-SmtpMigrationBatchMark -SetPath $script:set -Name 'Batch-02' -Mark ''
        (& $script:status 'Batch-02').Status | Should -Be 'Not run'
        { Set-SmtpMigrationBatchMark -SetPath $script:set -Name 'Batch-99' -Mark 'Done' } | Should -Throw
    }
    It 'never lets a mark hide what a run recorded' {
        Add-SmtpMigrationBatchRun -SetPath $script:set -Name 'Batch-01' -RunFolder (New-TestRun $script:root 'AD-run-1' -Results 'SUCCESS', 'FAILED')
        Set-SmtpMigrationBatchMark -SetPath $script:set -Name 'Batch-01' -Mark 'Skipped'
        (& $script:status 'Batch-01').Status | Should -Be 'Partly failed'
    }
    It 'sums up progress across the batches' {
        Add-SmtpMigrationBatchRun -SetPath $script:set -Name 'Batch-01' -RunFolder (New-TestRun $script:root 'AD-run-1' -Results 'SUCCESS', 'SUCCESS')
        Add-SmtpMigrationBatchRun -SetPath $script:set -Name 'Batch-02' -RunFolder (New-TestRun $script:root 'AD-run-2' -Results 'SUCCESS', 'FAILED')
        $p = Get-SmtpMigrationBatchProgress -Batches @(Get-SmtpMigrationBatches -SetPath $script:set)
        $p.Total | Should -Be 3; $p.Done | Should -Be 1; $p.Failed | Should -Be 1; $p.Pending | Should -Be 1
        $p.Changed | Should -Be 3; $p.Accounts | Should -Be 5
        $p.Text | Should -Be '1 of 3 batch(es) done, 1 still to run, 1 with failures. 3 of 5 account(s) changed.'
        (Get-SmtpMigrationBatchProgress -Batches @()).Text | Should -Be '0 of 0 batch(es) done, 0 still to run. 0 of 0 account(s) changed.'
    }
}

Describe 'Running failures again and deleting batch files' {
    BeforeEach {
        $script:root = Join-Path $TestDrive ("r-" + [guid]::NewGuid().ToString('N'))
        $script:folder = Join-Path (Join-Path $script:root 'AD-check') 'Batches'
        [void]@(Export-SmtpMigrationBatches -Preflight (New-TestPlan) -BatchSize 2 -OutputFolder $script:folder)
        $script:set = Join-Path $script:folder 'Batches.json'
    }

    It 'makes a new batch with only the failed accounts' {
        Add-SmtpMigrationBatchRun -SetPath $script:set -Name 'Batch-01' -RunFolder (New-TestRun $script:root 'AD-run-1' -Results 'SUCCESS', 'FAILED')
        $new = New-SmtpMigrationBatchRetry -SetPath $script:set -Name 'Batch-01'
        $new | Should -Be 'Batch-01-retry'
        $rows = @(Import-Csv -LiteralPath (Join-Path $script:folder 'Batch-01-retry.csv'))
        $rows.Count | Should -Be 1
        $rows[0].EmailAddress | Should -Be 'user2@old.example.com'
        $b = @(Get-SmtpMigrationBatches -SetPath $script:set | Where-Object { $_.Name -eq $new })[0]
        $b.Status | Should -Be 'Not run'; $b.RetryOf | Should -Be 'Batch-01'; $b.Accounts | Should -Be 1
        # A retry batch does not count its accounts twice.
        (Get-SmtpMigrationBatchProgress -Batches @(Get-SmtpMigrationBatches -SetPath $script:set)).Accounts | Should -Be 5
        New-SmtpMigrationBatchRetry -SetPath $script:set -Name 'Batch-01' | Should -Be 'Batch-01-retry2'
    }
    It 'refuses when there is nothing to run again' {
        { New-SmtpMigrationBatchRetry -SetPath $script:set -Name 'Batch-01' } | Should -Throw '*has not been run*'
        Add-SmtpMigrationBatchRun -SetPath $script:set -Name 'Batch-01' -RunFolder (New-TestRun $script:root 'AD-run-1')
        { New-SmtpMigrationBatchRetry -SetPath $script:set -Name 'Batch-01' } | Should -Throw '*has not been applied*'
        Add-SmtpMigrationBatchRun -SetPath $script:set -Name 'Batch-02' -RunFolder (New-TestRun $script:root 'AD-run-2' -Results 'SUCCESS', 'SUCCESS')
        { New-SmtpMigrationBatchRetry -SetPath $script:set -Name 'Batch-02' } | Should -Throw '*nothing to run again*'
    }
    It 'deletes the file of a batch that was never run, and drops it from the list' {
        Remove-SmtpMigrationBatchFile -SetPath $script:set -Name 'Batch-03' -Permanent
        Test-Path (Join-Path $script:folder 'Batch-03.csv') | Should -BeFalse
        @(Get-SmtpMigrationBatches -SetPath $script:set).Count | Should -Be 2
    }
    It 'keeps a batch that was run in the list, with its history, and leaves the run alone' {
        Add-SmtpMigrationBatchRun -SetPath $script:set -Name 'Batch-01' -RunFolder (New-TestRun $script:root 'AD-run-1' -Results 'SUCCESS', 'SUCCESS')
        Remove-SmtpMigrationBatchFile -SetPath $script:set -Name 'Batch-01' -Permanent
        $b = @(Get-SmtpMigrationBatches -SetPath $script:set | Where-Object { $_.Name -eq 'Batch-01' })[0]
        $b.Status | Should -Be 'Applied'; $b.FileExists | Should -BeFalse
        Test-Path (Join-Path $script:root 'AD-run-1\PreChange-Backup.json') | Should -BeTrue
    }
    It 'sends the file to the Recycle Bin by default' {
        Remove-SmtpMigrationBatchFile -SetPath $script:set -Name 'Batch-02'
        Test-Path (Join-Path $script:folder 'Batch-02.csv') | Should -BeFalse
    }
}
