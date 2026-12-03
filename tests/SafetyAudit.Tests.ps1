#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
    Regression tests for the independent safety audit (see docs/SAFETY_AUDIT.md).
    Every test runs against the engine's in-memory directory; nothing real is touched.
#>

BeforeAll {
    $root = Join-Path (Split-Path -Parent $PSScriptRoot) 'src\app'
    Get-Module SmtpMigration | Remove-Module -Force
    Import-Module (Join-Path $root 'SmtpMigration\SmtpMigration.psd1') -Force

    $script:Old = 'old.example.com'
    $script:New = 'new.example.gov'

    function New-AuditDirectory {
        param([object[]]$Objects, [string[]]$UpnSuffixes = @('corp.local', 'new.example.gov'))
        Connect-SmtpMigrationFakeDirectory -Objects $Objects -UpnSuffixes $UpnSuffixes | Out-Null
    }
    function Get-AuditFake([string]$Guid) { @(Get-SmtpMigrationFakeObject -ObjectGUID $Guid)[0] }
    function New-AuditUser {
        param([string]$Sam, [string]$Guid, [string]$Upn, [string[]]$Proxies, [string]$Target, [string]$HomeMDB)
        $p = @{ Type = 'User'; SamAccountName = $Sam; ObjectGUID = $Guid; ProxyAddresses = $Proxies }
        $primary = @($Proxies | Where-Object { $_ -cmatch '^SMTP:' })
        if ($primary.Count -gt 0) { $p['Mail'] = $primary[0].Substring(5) }
        if ($Upn) { $p['UserPrincipalName'] = $Upn }
        if ($Target) { $p['TargetAddress'] = $Target }
        if ($HomeMDB) { $p['HomeMDB'] = $HomeMDB }
        New-SmtpMigrationFakeObject @p
    }
    function Invoke-AuditRun {
        # Check, save, apply and save the results, the way the window and the command line do.
        param([string[]]$Identity, [switch]$UpdateUpn)
        $pre = Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -Identity $Identity) -OldDomain $script:Old -NewDomain $script:New -UpdateUpn:$UpdateUpn
        $paths = Save-SmtpMigrationPreflight -Preflight $pre -OutputFolder (Join-Path $TestDrive ([guid]::NewGuid()))
        $results = @(Invoke-SmtpMigrationApply -Preflight $pre -Confirmation 'APPLY')
        Save-SmtpMigrationResults -Results $results -Path $paths.ResultsCsv
        [pscustomobject]@{ Preflight = $pre; Paths = $paths; Results = $results }
    }

    $script:G1 = 'aaaaaaaa-0000-0000-0000-000000000001'
    $script:G2 = 'aaaaaaaa-0000-0000-0000-000000000002'
}

Describe 'Undo puts back a sign-in name that was empty before' {
    It 'clears the UPN the run added, and the address list and mail match the backup exactly' {
        $before = @('SMTP:nolan@old.example.com', 'X500:/o=Org/cn=nolan')
        New-AuditDirectory @(New-AuditUser -Sam 'nolan' -Guid $script:G1 -Proxies $before)
        $run = Invoke-AuditRun -Identity 'nolan' -UpdateUpn
        $run.Results[0].Result | Should -Be 'SUCCESS'
        (Get-AuditFake $script:G1).UserPrincipalName | Should -Be 'nolan@new.example.gov'

        $rb = @(Get-SmtpMigrationRollbackPlan -BackupPath $run.Paths.BackupJson)
        $rb[0].Status | Should -Be 'RESTORE'
        $rb[0].Note | Should -BeLike '*was empty before*'
        @(Invoke-SmtpMigrationRollback -RollbackPlan $rb -Confirmation 'ROLLBACK')[0].Result | Should -Be 'RESTORED'

        $after = Get-AuditFake $script:G1
        [string]$after.UserPrincipalName | Should -Be ''
        $after.proxyAddresses | Should -Be $before
        $after.mail | Should -Be 'nolan@old.example.com'
    }
}

Describe 'Undo only touches accounts the run changed' {
    BeforeEach {
        New-AuditDirectory @(
            (New-AuditUser -Sam 'amy' -Guid $script:G1 -Upn 'amy@corp.local' -Proxies @('SMTP:amy@old.example.com')),
            # Already on the new domain: the check looks at it (so it is in the backup) but skips it.
            (New-AuditUser -Sam 'bo' -Guid $script:G2 -Upn 'bo@corp.local' -Proxies @('SMTP:bo@new.example.gov'))
        )
        $script:run = Invoke-AuditRun -Identity @('amy', 'bo')
        # Later, someone else gives the skipped account a new alias.
        Set-SmtpMigrationFakeObjectValue -ObjectGUID $script:G2 -Property proxyAddresses -Value ([string[]]@('SMTP:bo@new.example.gov', 'smtp:bo.later@new.example.gov'))
    }

    It 'leaves the skipped account alone and restores the changed one' {
        $rb = @(Get-SmtpMigrationRollbackPlan -BackupPath $script:run.Paths.BackupJson)
        ($rb | Where-Object { $_.ObjectGUID -eq $script:G1 }).Status | Should -Be 'RESTORE'
        ($rb | Where-Object { $_.ObjectGUID -eq $script:G2 }).Status | Should -Be 'NOT CHANGED BY RUN'

        $res = @(Invoke-SmtpMigrationRollback -RollbackPlan $rb -Confirmation 'ROLLBACK')
        $res.Count | Should -Be 1
        (Get-AuditFake $script:G2).proxyAddresses | Should -Contain 'smtp:bo.later@new.example.gov'
        (Get-AuditFake $script:G1).proxyAddresses | Should -Be @('SMTP:amy@old.example.com')
    }

    It 'still offers every account with -AllObjects' {
        $rb = @(Get-SmtpMigrationRollbackPlan -BackupPath $script:run.Paths.BackupJson -AllObjects)
        ($rb | Where-Object { $_.ObjectGUID -eq $script:G2 }).Status | Should -Be 'RESTORE'
    }

    It 'includes an account whose apply failed half-way' {
        New-AuditDirectory @(New-AuditUser -Sam 'amy' -Guid $script:G1 -Upn 'amy@corp.local' -Proxies @('SMTP:amy@old.example.com'))
        $pre = Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -Identity 'amy') -OldDomain $script:Old -NewDomain $script:New -UpdateUpn
        $paths = Save-SmtpMigrationPreflight -Preflight $pre -OutputFolder (Join-Path $TestDrive ([guid]::NewGuid()))
        Set-SmtpMigrationFakeFailure -ObjectGUID $script:G1 -Stage Upn
        $results = @(Invoke-SmtpMigrationApply -Preflight $pre -Confirmation 'APPLY')
        Save-SmtpMigrationResults -Results $results -Path $paths.ResultsCsv
        $results[0].Result | Should -Be 'FAILED'
        @(Get-SmtpMigrationRollbackPlan -BackupPath $paths.BackupJson)[0].Status | Should -Be 'RESTORE'
    }
}

Describe 'Undo re-checks each account just before writing' {
    It 'writes nothing when the account changed after the undo preview' {
        New-AuditDirectory @(New-AuditUser -Sam 'amy' -Guid $script:G1 -Upn 'amy@corp.local' -Proxies @('SMTP:amy@old.example.com'))
        $run = Invoke-AuditRun -Identity 'amy'
        $rb = @(Get-SmtpMigrationRollbackPlan -BackupPath $run.Paths.BackupJson)
        $changed = [string[]]@(@((Get-AuditFake $script:G1).proxyAddresses) + 'smtp:amy.extra@new.example.gov')
        Set-SmtpMigrationFakeObjectValue -ObjectGUID $script:G1 -Property proxyAddresses -Value $changed

        $res = @(Invoke-SmtpMigrationRollback -RollbackPlan $rb -Confirmation 'ROLLBACK')
        $res[0].Result | Should -Be 'FAILED'
        $res[0].Error | Should -BeLike '*changed after the undo preview*'
        (Get-AuditFake $script:G1).proxyAddresses | Should -Be $changed
    }
}

Describe 'Undo refuses a backup whose address list is not readable' {
    It 'blocks the account instead of writing junk to the directory' {
        New-AuditDirectory @(New-AuditUser -Sam 'amy' -Guid $script:G1 -Upn 'amy@corp.local' -Proxies @('SMTP:amy@old.example.com'))
        $run = Invoke-AuditRun -Identity 'amy'
        $doc = Get-Content -LiteralPath $run.Paths.BackupJson -Raw | ConvertFrom-Json
        $doc.Objects[0].ProxyAddresses = @('@{value=System.Object[]; Count=1}')
        $doc | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $run.Paths.BackupJson -Encoding UTF8

        $rb = @(Get-SmtpMigrationRollbackPlan -BackupPath $run.Paths.BackupJson)
        $rb[0].Status | Should -Be 'BLOCKED'
        @(Invoke-SmtpMigrationRollback -RollbackPlan $rb -Confirmation 'ROLLBACK').Count | Should -Be 0
    }

    It 'reads the { value, Count } shape some PowerShell versions write for arrays' {
        New-AuditDirectory @(New-AuditUser -Sam 'amy' -Guid $script:G1 -Upn 'amy@corp.local' -Proxies @('SMTP:amy@old.example.com', 'smtp:a@old.example.com'))
        $run = Invoke-AuditRun -Identity 'amy'
        $doc = Get-Content -LiteralPath $run.Paths.BackupJson -Raw | ConvertFrom-Json
        $doc.Objects[0].ProxyAddresses = [pscustomobject]@{ value = @('SMTP:amy@old.example.com', 'smtp:a@old.example.com'); Count = 2 }
        $doc | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $run.Paths.BackupJson -Encoding UTF8

        $rb = @(Get-SmtpMigrationRollbackPlan -BackupPath $run.Paths.BackupJson)
        $rb[0].Status | Should -Be 'RESTORE'
        @(Invoke-SmtpMigrationRollback -RollbackPlan $rb -Confirmation 'ROLLBACK')[0].Result | Should -Be 'RESTORED'
        (Get-AuditFake $script:G1).proxyAddresses | Should -Be @('SMTP:amy@old.example.com', 'smtp:a@old.example.com')
    }
}

Describe 'Two rows of one list cannot be given the same address' {
    It 'keeps the first row READY and skips the second' {
        New-AuditDirectory @(
            (New-AuditUser -Sam 'amy' -Guid $script:G1 -Upn 'amy@corp.local' -Proxies @('SMTP:amy@old.example.com')),
            (New-AuditUser -Sam 'bo' -Guid $script:G2 -Upn 'bo@corp.local' -Proxies @('SMTP:bo@old.example.com'))
        )
        $targets = @(
            [pscustomobject]@{ Username = 'amy'; NewEmailAddress = 'info@new.example.gov' },
            [pscustomobject]@{ Username = 'bo'; NewEmailAddress = 'INFO@new.example.gov' }
        )
        $pre = Invoke-SmtpMigrationPreflight -Targets $targets -OldDomain $script:Old -NewDomain $script:New
        $pre.Plan[0].Status | Should -Be 'READY'
        $pre.Plan[1].Status | Should -Be 'SKIP'
        $pre.Plan[1].Reason | Should -BeLike '*clashes inside this list*'
    }

    It 'catches a new sign-in name that equals another row''s new alias' {
        New-AuditDirectory @(
            (New-AuditUser -Sam 'amy' -Guid $script:G1 -Upn 'amy@corp.local' -Proxies @('SMTP:amy@old.example.com', 'smtp:bo@old.example.com')),
            (New-AuditUser -Sam 'bo' -Guid $script:G2 -Upn 'bo@corp.local' -Proxies @('SMTP:robert@old.example.com'))
        )
        $pre = Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -Identity @('amy', 'bo')) -OldDomain $script:Old -NewDomain $script:New -UpdateUpn -UpnMode KeepUpnPrefix
        $pre.Plan[0].Status | Should -Be 'READY'
        $pre.Plan[1].Status | Should -Be 'SKIP'
    }
}

Describe 'Apply stops when the sign-in name changed after the check' {
    It 'writes nothing' {
        New-AuditDirectory @(New-AuditUser -Sam 'amy' -Guid $script:G1 -Upn 'amy@corp.local' -Proxies @('SMTP:amy@old.example.com'))
        $pre = Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -Identity 'amy') -OldDomain $script:Old -NewDomain $script:New -UpdateUpn -UpnMode KeepUpnPrefix
        Set-SmtpMigrationFakeObjectValue -ObjectGUID $script:G1 -Property UserPrincipalName -Value 'amy.married@corp.local'
        $res = @(Invoke-SmtpMigrationApply -Preflight $pre -Confirmation 'APPLY')
        $res[0].Result | Should -Be 'FAILED'
        $res[0].PartialChange | Should -Be 'No'
        (Get-AuditFake $script:G1).proxyAddresses | Should -Be @('SMTP:amy@old.example.com')
        (Get-AuditFake $script:G1).UserPrincipalName | Should -Be 'amy.married@corp.local'
    }
}

Describe 'A failing progress callback never stops a run half-way' {
    It 'still changes and reports every account' {
        New-AuditDirectory @(
            (New-AuditUser -Sam 'amy' -Guid $script:G1 -Upn 'amy@corp.local' -Proxies @('SMTP:amy@old.example.com')),
            (New-AuditUser -Sam 'bo' -Guid $script:G2 -Upn 'bo@corp.local' -Proxies @('SMTP:bo@old.example.com'))
        )
        $pre = Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -Identity @('amy', 'bo')) -OldDomain $script:Old -NewDomain $script:New
        $res = @(Invoke-SmtpMigrationApply -Preflight $pre -Confirmation 'APPLY' -OnProgress { throw 'window closed' })
        $res.Count | Should -Be 2
        @($res | Where-Object { $_.Result -eq 'SUCCESS' }).Count | Should -Be 2
    }
}

Describe 'Point mail to Microsoft 365 never replaces an outside targetAddress' {
    BeforeAll {
        $script:Routing = 'contoso.mail.onmicrosoft.com'
    }
    It 'skips a mail user that forwards to an outside mailbox' {
        $o = New-AuditUser -Sam 'vendor' -Guid $script:G1 -Proxies @('SMTP:vendor@old.example.com') -Target 'SMTP:vendor@partner.example.org'
        $r = Get-MigRoutingProposal -Object $o -Proxies @('SMTP:vendor@old.example.com') -IsGroup $false -Change TargetAddress -RoutingDomain $script:Routing
        $r.Status | Should -Be 'SKIP'
        $r.Reason | Should -BeLike '*points somewhere other than Microsoft 365*'
    }
    It 'is not fooled by a look-alike domain' {
        $o = New-AuditUser -Sam 'vendor' -Guid $script:G1 -Proxies @('SMTP:vendor@old.example.com') -Target 'SMTP:x@onmicrosoft.com.example.org'
        (Get-MigRoutingProposal -Object $o -Proxies @('SMTP:vendor@old.example.com') -IsGroup $false -Change TargetAddress -RoutingDomain $script:Routing).Status | Should -Be 'SKIP'
    }
    It 'still sets an empty one and corrects one that already points to Microsoft 365' -TestCases @(
        @{ Target = '' }, @{ Target = 'SMTP:old.alias@contoso.mail.onmicrosoft.com' }
    ) {
        $o = New-AuditUser -Sam 'pat' -Guid $script:G1 -Proxies @('SMTP:pat@old.example.com') -Target $Target
        $r = Get-MigRoutingProposal -Object $o -Proxies @('SMTP:pat@old.example.com') -IsGroup $false -Change TargetAddress -RoutingDomain $script:Routing
        $r.Status | Should -Be 'READY'
        $r.Extra['ProposedTargetAddress'] | Should -Be 'SMTP:pat@contoso.mail.onmicrosoft.com'
    }
}

Describe 'Exchange Online: a sign-in name that cannot be read is an error, not "none"' {
    It 'reports the row as ERROR so the sign-in name is never changed without a backup of it' {
        Connect-SmtpMigrationFakeDirectory -Objects @() -AcceptedDomains @('old.example.com', 'new.example.gov') | Out-Null
        InModuleScope SmtpMigration {
            $script:Fake = $null    # use the real Exchange Online code path with mocked cmdlets
            function Get-EXORecipient { }
            function Get-User { }
            Mock Get-EXORecipient {
                [pscustomobject]@{ Guid = 'bbbbbbbb-0000-0000-0000-000000000001'; Alias = 'cam'; DisplayName = 'Cam'; Name = 'Cam'; RecipientTypeDetails = 'UserMailbox'
                    PrimarySmtpAddress = 'cam@old.example.com'; EmailAddresses = @('SMTP:cam@old.example.com'); IsDirSynced = $false }
            }
            Mock Get-User { throw 'The operation timed out.' }
            try {
                $pre = Invoke-SmtpMigrationPreflight -Directory EXO -Targets @([pscustomobject]@{ EmailAddress = 'cam@old.example.com' }) -OldDomain 'old.example.com' -NewDomain 'new.example.gov' -UpdateUpn
                $pre.Plan[0].Status | Should -Be 'ERROR'
                $pre.Plan[0].Reason | Should -BeLike '*timed out*'
                @($pre.Backup).Count | Should -Be 0
            }
            finally { $script:Cloud.Connected = $false; $script:Ad.Connected = $false }
        }
    }
}

Describe 'Exchange commands never wait on a hidden confirmation prompt' {
    It 'passes -Confirm:$false to the Exchange Online address and sign-in changes' {
        Connect-SmtpMigrationFakeDirectory -Objects @() -AcceptedDomains @('old.example.com', 'new.example.gov') | Out-Null
        InModuleScope SmtpMigration {
            $script:Fake = $null
            $script:Seen = New-Object System.Collections.Generic.List[object]
            function Get-EXORecipient { }
            function Get-User { }
            function Set-Mailbox { param($Identity, $EmailAddresses, $WindowsEmailAddress, $MicrosoftOnlineServicesID, [switch]$Confirm) $script:Seen.Add($PSBoundParameters) }
            Mock Get-EXORecipient {
                [pscustomobject]@{ Guid = 'bbbbbbbb-0000-0000-0000-000000000001'; Alias = 'cam'; DisplayName = 'Cam'; Name = 'Cam'; RecipientTypeDetails = 'UserMailbox'
                    PrimarySmtpAddress = 'cam@old.example.com'; EmailAddresses = @('SMTP:cam@old.example.com'); IsDirSynced = $false }
            }
            Mock Get-User { [pscustomobject]@{ UserPrincipalName = 'cam@old.example.com' } }
            try {
                Set-MigProxyAndMail -ObjectGUID 'bbbbbbbb-0000-0000-0000-000000000001' -Directory EXO -ProxyAddresses @('smtp:cam@old.example.com', 'SMTP:cam@new.example.gov') -Mail 'cam@new.example.gov'
                Set-MigUpn -ObjectGUID 'bbbbbbbb-0000-0000-0000-000000000001' -Directory EXO -UserPrincipalName 'cam@new.example.gov'
                $script:Seen.Count | Should -Be 3
                foreach ($call in $script:Seen) {
                    $call.ContainsKey('Confirm') | Should -BeTrue
                    [bool]$call['Confirm'] | Should -BeFalse
                }
                { Set-MigUpn -ObjectGUID 'bbbbbbbb-0000-0000-0000-000000000001' -Directory EXO -UserPrincipalName '' } | Should -Throw '*cannot be cleared*'
            }
            finally { $script:Cloud.Connected = $false; $script:Ad.Connected = $false }
        }
    }
}
