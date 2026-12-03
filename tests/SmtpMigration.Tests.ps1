#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
    Run from the project folder:
        Invoke-Pester -Path .\tests -Output Detailed

    No Active Directory is needed. The engine runs against its in-memory fake
    directory, and the real AD adapter is checked by mocking the AD cmdlets.
#>

BeforeAll {
    $root = Join-Path (Split-Path -Parent $PSScriptRoot) 'src\app'
    Get-Module SmtpMigration | Remove-Module -Force
    Import-Module (Join-Path $root 'SmtpMigration\SmtpMigration.psd1') -Force

    $script:Old = 'old.example.com'
    $script:New = 'new.example.gov'

    function New-TestDirectory {
        param([object[]]$Objects, [string[]]$UpnSuffixes = @('corp.local', 'new.example.gov'))
        Connect-SmtpMigrationFakeDirectory -Objects $Objects -UpnSuffixes $UpnSuffixes | Out-Null
    }

    function Get-Fake([string]$Guid) { @(Get-SmtpMigrationFakeObject -ObjectGUID $Guid)[0] }

    $script:JohnGuid = '11111111-1111-1111-1111-111111111111'
    $script:John = New-SmtpMigrationFakeObject -Type User -SamAccountName 'jsmith' -Name 'John Smith' -ObjectGUID $script:JohnGuid `
        -UserPrincipalName 'jsmith@corp.local' -Mail 'john.smith@old.example.com' -ProxyAddresses @(
        'SMTP:john.smith@old.example.com',
        'smtp:jsmith@old.example.com',
        'smtp:jsmith@tenant.mail.onmicrosoft.com',
        'X500:/o=Org/ou=Exchange/cn=Recipients/cn=jsmith'
    )
}

Describe 'Domain input' {
    It 'normalizes case, whitespace and a leading @' {
        ConvertTo-SmtpMigrationDomain '  @New.Example.GOV ' | Should -Be 'new.example.gov'
    }
    It 'rejects junk' -TestCases @(@{ D = '' }, @{ D = 'nodot' }, @{ D = 'bad domain.com' }, @{ D = 'a@b.com' }, @{ D = '-x.com' }) {
        { ConvertTo-SmtpMigrationDomain $D } | Should -Throw
    }
}

Describe 'Address logic (pure functions)' {
    It 'keeps every address, demotes the old primary, adds matching aliases, promotes the new primary once' {
        $set = @(New-MigProxyAddressSet -ProxyAddresses $script:John.proxyAddresses -OldPrimary 'john.smith@old.example.com' `
                -NewPrimary 'john.smith@new.example.gov' -OldDomain $script:Old -NewDomain $script:New)

        $set | Should -Contain 'smtp:john.smith@old.example.com'
        $set | Should -Contain 'smtp:jsmith@old.example.com'
        $set | Should -Contain 'smtp:jsmith@new.example.gov'
        $set | Should -Contain 'smtp:jsmith@tenant.mail.onmicrosoft.com'
        $set | Should -Contain 'X500:/o=Org/ou=Exchange/cn=Recipients/cn=jsmith'
        @($set | Where-Object { $_ -cmatch '^SMTP:' }) | Should -Be @('SMTP:john.smith@new.example.gov')
        @($set | Where-Object { $_ -ieq 'smtp:john.smith@new.example.gov' }).Count | Should -Be 1
        $set.Count | Should -Be 6
    }

    It 'turns an existing new-domain alias into the primary without duplicating it' {
        $set = @(New-MigProxyAddressSet -ProxyAddresses @('SMTP:a@old.example.com', 'smtp:A@New.Example.gov') -OldPrimary 'a@old.example.com' `
                -NewPrimary 'a@new.example.gov' -OldDomain $script:Old -NewDomain $script:New)
        $set | Should -Be @('smtp:a@old.example.com', 'SMTP:a@new.example.gov')
    }

    It 'emits a flat list of new-domain addresses (two old aliases => two new addresses)' {
        $new = @(Get-MigNewDomainAddresses -ProxyAddresses $script:John.proxyAddresses -OldDomain $script:Old -NewDomain $script:New -NewPrimary 'john.smith@new.example.gov')
        $new.Count | Should -Be 2
        $new[0] | Should -BeOfType [string]
        $new | Should -Contain 'jsmith@new.example.gov'
    }

    It 'proposes UPNs in both modes' {
        Get-MigProposedUpn -CurrentUpn 'jsmith@corp.local' -NewPrimary 'john.smith@new.example.gov' -NewDomain $script:New -Mode SmtpPrefix | Should -Be 'john.smith@new.example.gov'
        Get-MigProposedUpn -CurrentUpn 'jsmith@corp.local' -NewPrimary 'john.smith@new.example.gov' -NewDomain $script:New -Mode KeepUpnPrefix | Should -Be 'jsmith@new.example.gov'
    }
}

Describe 'Original script regression: @() around a function that returns ,$array' {
    # Verbatim copies of two helpers from the original script.
    BeforeAll {
        function Get-SmtpAddressesForDomain {
            param([Parameter(Mandatory = $true)] $AdObject, [Parameter(Mandatory = $true)] [string]$Domain)
            $addresses = New-Object System.Collections.Generic.List[string]
            $seen = @{}
            foreach ($address in @($AdObject.proxyAddresses)) {
                if ([string]::IsNullOrWhiteSpace($address) -or $address -inotmatch "^smtp:") { continue }
                $email = $address.Substring(5)
                $atIndex = $email.LastIndexOf("@")
                if ($atIndex -lt 1 -or $atIndex -eq ($email.Length - 1)) { continue }
                $domainPart = $email.Substring($atIndex + 1)
                if ($domainPart -ine $Domain) { continue }
                $key = $email.ToLowerInvariant()
                if (-not $seen.ContainsKey($key)) { $seen[$key] = $true; $addresses.Add($email) }
            }
            return , $addresses.ToArray()
        }
    }

    It 'documents how the original behaves (this shows whether the nesting bug is real on this PowerShell version)' {
        $wrapped = @(Get-SmtpAddressesForDomain -AdObject $script:John -Domain $script:Old)
        Write-Host "    Original pattern: @(...).Count = $($wrapped.Count); first element type = $($wrapped[0].GetType().Name)"
        # If Count is 1 and the element is String[], every caller in the original that does
        # foreach ($x in @(Get-...)) receives the whole array as one item.
        $wrapped.Count | Should -BeIn @(1, 2)
    }
}

Describe 'Target input' {
    It 'reads a pasted list: emails vs names, ignores comments and blanks' {
        $rows = @(Import-SmtpMigrationTargets -Identity "# header`r`njsmith`r`n`r`n  sales@old.example.com  ")
        $rows.Count | Should -Be 2
        $rows[0].Username | Should -Be 'jsmith'
        $rows[1].EmailAddress | Should -Be 'sales@old.example.com'
    }

    It 'rejects a CSV with no supported column' {
        $csv = Join-Path $TestDrive 'bad.csv'
        "Foo,Bar`r`n1,2" | Set-Content -LiteralPath $csv
        { Import-SmtpMigrationTargets -CsvPath $csv } | Should -Throw '*at least one of these columns*'
    }

    It 'drops CSV rows whose supported columns are all blank' {
        $csv = Join-Path $TestDrive 'ok.csv'
        "Username,EmailAddress,Notes`r`njsmith,,x`r`n,,only notes" | Set-Content -LiteralPath $csv
        @(Import-SmtpMigrationTargets -CsvPath $csv).Count | Should -Be 1
    }
}

Describe 'Preflight' {
    BeforeEach {
        $script:groupGuid = '22222222-2222-2222-2222-222222222222'
        New-TestDirectory @(
            $script:John
            New-SmtpMigrationFakeObject -Type Group -SamAccountName 'sales' -Name 'Sales Team' -ObjectGUID $script:groupGuid -Mail 'sales@old.example.com' -ProxyAddresses @('SMTP:sales@old.example.com')
            New-SmtpMigrationFakeObject -Type User -SamAccountName 'bwalker' -Name 'Ben Walker' -UserPrincipalName 'bwalker@corp.local' -ProxyAddresses @('SMTP:ben@old.example.com')
            New-SmtpMigrationFakeObject -Type Contact -SamAccountName 'c1' -Name 'Contact' -Mail 'ben@new.example.gov' -ProxyAddresses @()
            New-SmtpMigrationFakeObject -Type User -SamAccountName 'ckerr' -Name 'Chris Kerr' -UserPrincipalName 'ckerr@corp.local' -ProxyAddresses @('SMTP:chris@new.example.gov')
            New-SmtpMigrationFakeObject -Type User -SamAccountName 'two' -Name 'Two Primaries' -ProxyAddresses @('SMTP:a@old.example.com', 'SMTP:b@old.example.com')
            New-SmtpMigrationFakeObject -Type User -SamAccountName 'other' -Name 'Other Domain' -ProxyAddresses @('SMTP:x@other.org')
            New-SmtpMigrationFakeObject -Type User -SamAccountName 'jane1' -Name 'Jane Smith' -ProxyAddresses @('SMTP:jane1@old.example.com')
            New-SmtpMigrationFakeObject -Type User -SamAccountName 'jane2' -Name 'Jane Smith' -ProxyAddresses @('SMTP:jane2@old.example.com')
            New-SmtpMigrationFakeObject -Type User -SamAccountName 'aliasonly' -Name 'Alias Only' -ProxyAddresses @('SMTP:primary@old.example.com', 'smtp:findme@old.example.com')
        )
    }

    It 'classifies every kind of input correctly and changes nothing' {
        $targets = @(Import-SmtpMigrationTargets -Identity @('jsmith', 'sales', 'bwalker', 'ckerr', 'two', 'other', 'Jane Smith', 'nobody', 'jsmith', 'findme@old.example.com'))
        $p = Invoke-SmtpMigrationPreflight -Targets $targets -OldDomain $script:Old -NewDomain $script:New
        $plan = @($p.Plan)
        $plan.Count | Should -Be 10

        $plan[0].Status | Should -Be 'READY'
        $plan[0].ProposedPrimarySMTP | Should -Be 'john.smith@new.example.gov'
        $plan[0].NewAliases | Should -Be 'jsmith@new.example.gov'

        $plan[1].Status | Should -Be 'READY'
        $plan[1].ObjectType | Should -Be 'Group'

        $plan[2].Status | Should -Be 'SKIP'
        $plan[2].Reason | Should -BeLike '*already used by contact*'       # mail-only conflict (original script missed this)

        $plan[3].Reason | Should -BeLike 'Already migrated*'
        $plan[4].Reason | Should -BeLike '*exactly one primary*found 2*'
        $plan[5].Reason | Should -BeLike '*does not use @old.example.com*'
        $plan[6].Reason | Should -BeLike 'More than one object matched*'
        $plan[7].Reason | Should -BeLike 'No matching user or group*'
        $plan[8].Reason | Should -BeLike 'Duplicate*'
        $plan[9].Status | Should -Be 'READY'                               # found through a proxy alias, not mail
        $plan[9].SamAccountName | Should -Be 'aliasonly'

        (Get-Fake $script:JohnGuid).proxyAddresses | Should -Be $script:John.proxyAddresses
    }

    It 'backs up every resolved object once' {
        $targets = @(Import-SmtpMigrationTargets -Identity @('jsmith', 'jsmith', 'sales'))
        $p = Invoke-SmtpMigrationPreflight -Targets $targets -OldDomain $script:Old -NewDomain $script:New
        @($p.Backup).Count | Should -Be 2
    }

    It 'detects a conflict on a secondary alias, not just the primary' {
        Connect-SmtpMigrationFakeDirectory -Objects @(
            $script:John
            New-SmtpMigrationFakeObject -Type User -SamAccountName 'squatter' -ProxyAddresses @('SMTP:jsmith@new.example.gov')
        ) | Out-Null
        $p = Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -Identity 'jsmith') -OldDomain $script:Old -NewDomain $script:New
        $p.Plan[0].Status | Should -Be 'SKIP'
        $p.Plan[0].Reason | Should -BeLike '*jsmith@new.example.gov is already used by user*'
    }

    It 'refuses UPN updates when the new domain is not a UPN suffix' {
        Connect-SmtpMigrationFakeDirectory -Objects @($script:John) -UpnSuffixes @('corp.local') | Out-Null
        { Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -Identity 'jsmith') -OldDomain $script:Old -NewDomain $script:New -UpdateUpn } |
            Should -Throw '*not a UPN suffix*'
    }

    It 'returns one result even when the progress callback writes output (the window does)' {
        New-TestDirectory -Objects @($script:John)
        $p = Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -Identity 'jsmith') -OldDomain $script:Old -NewDomain $script:New -OnProgress { param($i, $t, $x) 'noise'; $null }
        @($p).Count | Should -Be 1
        $p.Settings | Should -Not -BeNullOrEmpty
    }

    It 'skips when the proposed UPN is taken' {
        # No jsmith@ alias, so only the UPN (not an address) clashes with 'other'.
        Connect-SmtpMigrationFakeDirectory -UpnSuffixes @('new.example.gov') -Objects @(
            New-SmtpMigrationFakeObject -Type User -SamAccountName 'jsmith' -Name 'John Smith' -UserPrincipalName 'jsmith@corp.local' -Mail 'john.smith@old.example.com' -ProxyAddresses @('SMTP:john.smith@old.example.com')
            New-SmtpMigrationFakeObject -Type User -SamAccountName 'other' -UserPrincipalName 'jsmith@new.example.gov' -ProxyAddresses @()
        ) | Out-Null
        $p = Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -Identity 'jsmith') -OldDomain $script:Old -NewDomain $script:New -UpdateUpn -UpnMode KeepUpnPrefix
        $p.Plan[0].Status | Should -Be 'SKIP'
        $p.Plan[0].Reason | Should -BeLike 'Proposed UPN already in use*'
    }

    It 'turns a lookup exception into an ERROR row instead of aborting the run' {
        Mock -ModuleName SmtpMigration Find-MigUser { throw 'The server is not operational' } -ParameterFilter { $Value -eq 'boom' }
        $p = Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -Identity @('boom', 'jsmith')) -OldDomain $script:Old -NewDomain $script:New
        $p.Plan[0].Status | Should -Be 'ERROR'
        $p.Plan[0].Reason | Should -BeLike '*not operational*'
        $p.Plan[1].Status | Should -Be 'READY'
    }
}

Describe 'Apply' {
    BeforeEach {
        New-TestDirectory @($script:John) -UpnSuffixes @('new.example.gov')
        $script:targets = @(Import-SmtpMigrationTargets -Identity 'jsmith')
    }

    It 'refuses to run without the exact word APPLY' -TestCases @(@{ C = '' }, @{ C = 'apply' }, @{ C = 'yes' }) {
        $p = Invoke-SmtpMigrationPreflight -Targets $script:targets -OldDomain $script:Old -NewDomain $script:New
        { Invoke-SmtpMigrationApply -Preflight $p -Confirmation $C } | Should -Throw '*APPLY*'
        (Get-Fake $script:JohnGuid).mail | Should -Be 'john.smith@old.example.com'
    }

    It 'writes exactly the planned addresses, mail and UPN, and verifies them' {
        $p = Invoke-SmtpMigrationPreflight -Targets $script:targets -OldDomain $script:Old -NewDomain $script:New -UpdateUpn
        $r = @(Invoke-SmtpMigrationApply -Preflight $p -Confirmation 'APPLY')

        $r[0].Result | Should -Be 'SUCCESS'
        $r[0].UPNResult | Should -Be 'Updated'

        $after = Get-Fake $script:JohnGuid
        $after.mail | Should -Be 'john.smith@new.example.gov'
        $after.UserPrincipalName | Should -Be 'john.smith@new.example.gov'
        @($after.proxyAddresses | Where-Object { $_ -cmatch '^SMTP:' }) | Should -Be @('SMTP:john.smith@new.example.gov')
        $after.proxyAddresses | Should -Contain 'smtp:john.smith@old.example.com'
        $after.proxyAddresses | Should -Contain 'smtp:jsmith@new.example.gov'
        $after.proxyAddresses | Should -Contain 'X500:/o=Org/ou=Exchange/cn=Recipients/cn=jsmith'
    }

    It 'does not write if the object changed after preflight' {
        $p = Invoke-SmtpMigrationPreflight -Targets $script:targets -OldDomain $script:Old -NewDomain $script:New
        Set-SmtpMigrationFakeObjectValue -ObjectGUID $script:JohnGuid -Property proxyAddresses -Value @('SMTP:someone.else@old.example.com')
        $r = @(Invoke-SmtpMigrationApply -Preflight $p -Confirmation 'APPLY')
        $r[0].Result | Should -Be 'FAILED'
        $r[0].PartialChange | Should -Be 'No'
        (Get-Fake $script:JohnGuid).proxyAddresses | Should -Be @('SMTP:someone.else@old.example.com')
    }

    It 'does not write if a conflicting address appeared after preflight' {
        $p = Invoke-SmtpMigrationPreflight -Targets $script:targets -OldDomain $script:Old -NewDomain $script:New
        $store = @($script:John, (New-SmtpMigrationFakeObject -Type User -SamAccountName 'late' -ProxyAddresses @('SMTP:jsmith@new.example.gov')))
        Connect-SmtpMigrationFakeDirectory -Objects $store -UpnSuffixes @('new.example.gov') | Out-Null
        $r = @(Invoke-SmtpMigrationApply -Preflight $p -Confirmation 'APPLY')
        $r[0].Result | Should -Be 'FAILED'
        $r[0].Error | Should -BeLike '*conflict appeared after preflight*'
        (Get-Fake $script:JohnGuid).mail | Should -Be 'john.smith@old.example.com'
    }

    It 'reports a partial change when the UPN write fails after the address write' {
        $p = Invoke-SmtpMigrationPreflight -Targets $script:targets -OldDomain $script:Old -NewDomain $script:New -UpdateUpn
        Set-SmtpMigrationFakeFailure -ObjectGUID $script:JohnGuid -Stage Upn
        $r = @(Invoke-SmtpMigrationApply -Preflight $p -Confirmation 'APPLY')
        $r[0].Result | Should -Be 'FAILED'
        $r[0].PartialChange | Should -BeLike 'YES*'
    }

    It 'keeps going after one object fails' {
        $janeGuid = '33333333-3333-3333-3333-333333333333'
        New-TestDirectory @($script:John, (New-SmtpMigrationFakeObject -Type User -SamAccountName 'jane' -ObjectGUID $janeGuid -ProxyAddresses @('SMTP:jane@old.example.com')))
        $p = Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -Identity @('jsmith', 'jane')) -OldDomain $script:Old -NewDomain $script:New
        Set-SmtpMigrationFakeFailure -ObjectGUID $script:JohnGuid -Stage Proxy
        $r = @(Invoke-SmtpMigrationApply -Preflight $p -Confirmation 'APPLY')
        $r[0].Result | Should -Be 'FAILED'
        $r[1].Result | Should -Be 'SUCCESS'
        (Get-Fake $janeGuid).mail | Should -Be 'jane@new.example.gov'
    }
}

Describe 'Pilot selection (leave out / put back)' {
    BeforeEach {
        New-TestDirectory @($script:John) -UpnSuffixes @('new.example.gov')
        $script:p = Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -Identity @('jsmith', 'nobody')) -OldDomain $script:Old -NewDomain $script:New
    }

    It 'leaves out and puts back a selected row' {
        Set-SmtpMigrationPlanInclusion -Preflight $script:p -ObjectGUID @($script:JohnGuid) -Include $false | Should -Be 1
        $script:p.Plan[0].Status | Should -Be 'EXCLUDED'
        Set-SmtpMigrationPlanInclusion -Preflight $script:p -ObjectGUID @($script:JohnGuid) -Include $true | Should -Be 1
        $script:p.Plan[0].Status | Should -Be 'READY'
    }

    # Regression (1.0.0): "Put back selected" with only rows that have no object (or nothing) selected
    # passed $null, because a function's empty array unrolls, and the app stopped with
    # "Cannot bind argument to parameter 'ObjectGUID' because it is null."
    It 'does nothing, without an error, when the selection has no objects' -TestCases @(@{ Include = $true }, @{ Include = $false }) {
        function Get-NoSelection { @(@() | ForEach-Object { $_ }) }
        { Set-SmtpMigrationPlanInclusion -Preflight $script:p -ObjectGUID (Get-NoSelection) -Include $Include } | Should -Not -Throw
        Set-SmtpMigrationPlanInclusion -Preflight $script:p -ObjectGUID $null -Include $Include | Should -Be 0
        Set-SmtpMigrationPlanInclusion -Preflight $script:p -ObjectGUID @('') -Include $Include | Should -Be 0
        $script:p.Plan[0].Status | Should -Be 'READY'
    }
}

Describe 'Backup files and rollback' {
    BeforeEach {
        New-TestDirectory @($script:John) -UpnSuffixes @('new.example.gov')
        $script:p = Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -Identity 'jsmith') -OldDomain $script:Old -NewDomain $script:New -UpdateUpn
        $script:paths = Save-SmtpMigrationPreflight -Preflight $script:p -OutputFolder (Join-Path $TestDrive ([guid]::NewGuid()))
    }

    It 'writes a JSON backup that round-trips every proxy address' {
        $doc = Get-Content -LiteralPath $script:paths.BackupJson -Raw | ConvertFrom-Json
        @($doc.Objects).Count | Should -Be 1
        @($doc.Objects[0].ProxyAddresses) | Should -Be $script:John.proxyAddresses
        Test-Path -LiteralPath $script:paths.PlanCsv | Should -BeTrue
        Test-Path -LiteralPath $script:paths.BackupCsv | Should -BeTrue
    }

    It 'shows nothing to restore before apply' {
        $rb = @(Get-SmtpMigrationRollbackPlan -BackupPath $script:paths.BackupJson)
        $rb[0].Status | Should -Be 'UNCHANGED'
    }

    It 'restores proxyAddresses, mail and UPN exactly after apply' {
        Invoke-SmtpMigrationApply -Preflight $script:p -Confirmation 'APPLY' | Out-Null
        $rb = @(Get-SmtpMigrationRollbackPlan -BackupPath $script:paths.BackupJson)
        $rb[0].Status | Should -Be 'RESTORE'
        $rb[0].AddressesToRemove | Should -BeLike '*SMTP:john.smith@new.example.gov*'

        { Invoke-SmtpMigrationRollback -RollbackPlan $rb -Confirmation 'rollback' } | Should -Throw '*ROLLBACK*'

        $res = @(Invoke-SmtpMigrationRollback -RollbackPlan $rb -Confirmation 'ROLLBACK')
        $res[0].Result | Should -Be 'RESTORED'

        $after = Get-Fake $script:JohnGuid
        $after.proxyAddresses | Should -Be $script:John.proxyAddresses
        $after.mail | Should -Be 'john.smith@old.example.com'
        $after.UserPrincipalName | Should -Be 'jsmith@corp.local'
    }

    It 'rejects a file that is not one of its backups' {
        $bogus = Join-Path $TestDrive 'bogus.json'
        '{"hello":"world"}' | Set-Content -LiteralPath $bogus
        { Get-SmtpMigrationRollbackPlan -BackupPath $bogus } | Should -Throw '*not a PreChange-Backup.json*'
    }
}

Describe 'LDAP filters (AD back-end, no RSAT)' {
    It 'escapes special characters in conflict searches' {
        Get-MigLdapFilter -Kind Owner -Value 'o(dd)*@new.example.gov' |
            Should -Be '(|(proxyAddresses=smtp:o\28dd\29\2a@new.example.gov)(mail=o\28dd\29\2a@new.example.gov)(userPrincipalName=o\28dd\29\2a@new.example.gov))'
    }
    It 'limits user lookups to people and keeps the UPN-prefix wildcard' {
        Get-MigLdapFilter -Kind User -By UserPrincipalNamePrefix -Value 'j*smith' |
            Should -Be '(&(objectCategory=person)(objectClass=user)(userPrincipalName=j\2asmith@*))'
    }
    It 'builds group lookups' {
        Get-MigLdapFilter -Kind Group -By Name -Value 'Sales (All)' | Should -Be '(&(objectClass=group)(name=Sales \28All\29))'
    }
}

Describe 'Exchange Online writes (EXO cmdlets mocked)' {
    BeforeAll {
        InModuleScope SmtpMigration {
            # Stand-ins so Pester can mock these where the Exchange Online module is not installed.
            if (-not (Get-Command Get-EXORecipient -ErrorAction SilentlyContinue)) {
                function script:Get-EXORecipient { param($Identity, $Filter, $Properties, $ResultSize, $RecipientTypeDetails, $ErrorAction) }
                function script:Get-User { param($Identity, $Filter, $ResultSize, $ErrorAction) }
                function script:Set-Mailbox { param($Identity, $EmailAddresses, $WindowsEmailAddress, $MicrosoftOnlineServicesID, $ErrorAction) }
                function script:Set-MailUser { param($Identity, $EmailAddresses, $PrimarySmtpAddress, $MicrosoftOnlineServicesID, $ErrorAction) }
                function script:Set-DistributionGroup { param($Identity, $EmailAddresses, $PrimarySmtpAddress, $BypassSecurityGroupManagerCheck, $ErrorAction) }
                function script:Set-UnifiedGroup { param($Identity, $EmailAddresses, $PrimarySmtpAddress, $ErrorAction) }
            }
        }
    }

    BeforeEach {
        InModuleScope SmtpMigration {
            $script:Fake = $null
            $script:Cloud.Connected = $true
            $script:Cloud.Mode = 'ExchangeOnline'
        }
    }

    It 'adds aliases first, then sets the primary with -WindowsEmailAddress, and never removes during a migration' {
        Mock -ModuleName SmtpMigration Get-EXORecipient {
            [pscustomobject]@{ Guid = 'g1'; Alias = 'info'; DisplayName = 'Info'; RecipientTypeDetails = 'SharedMailbox'; PrimarySmtpAddress = 'info@old.example.com'
                EmailAddresses = @('SMTP:info@old.example.com', 'SPO:SPO_x'); IsDirSynced = $false }
        }
        Mock -ModuleName SmtpMigration Get-User { [pscustomobject]@{ UserPrincipalName = 'info@tenant.onmicrosoft.com' } }
        Mock -ModuleName SmtpMigration Set-Mailbox { }

        InModuleScope SmtpMigration {
            Set-MigProxyAndMail -ObjectGUID 'g1' -Directory EXO -ProxyAddresses @('smtp:info@old.example.com', 'SPO:SPO_x', 'SMTP:info@new.example.gov') -Mail 'info@new.example.gov'
        }

        Should -Invoke -ModuleName SmtpMigration Set-Mailbox -Times 1 -ParameterFilter { $EmailAddresses -and $EmailAddresses.Add -contains 'smtp:info@new.example.gov' }
        Should -Invoke -ModuleName SmtpMigration Set-Mailbox -Times 1 -ParameterFilter { $WindowsEmailAddress -eq 'info@new.example.gov' }
        Should -Invoke -ModuleName SmtpMigration Set-Mailbox -Times 0 -ParameterFilter { $EmailAddresses -and $EmailAddresses.ContainsKey('Remove') }
    }

    It 'uses Set-UnifiedGroup -PrimarySmtpAddress for Microsoft 365 groups' {
        Mock -ModuleName SmtpMigration Get-EXORecipient {
            [pscustomobject]@{ Guid = 'g2'; Alias = 'projects'; DisplayName = 'Projects'; RecipientTypeDetails = 'GroupMailbox'; PrimarySmtpAddress = 'projects@old.example.com'
                EmailAddresses = @('SMTP:projects@old.example.com'); IsDirSynced = $false }
        }
        Mock -ModuleName SmtpMigration Set-UnifiedGroup { }
        InModuleScope SmtpMigration {
            Set-MigProxyAndMail -ObjectGUID 'g2' -Directory EXO -ProxyAddresses @('smtp:projects@old.example.com', 'SMTP:projects@new.example.gov') -Mail 'projects@new.example.gov'
        }
        Should -Invoke -ModuleName SmtpMigration Set-UnifiedGroup -Times 1 -ParameterFilter { $PrimarySmtpAddress -eq 'projects@new.example.gov' }
    }
}

Describe 'Hybrid routing decisions (pure function)' {
    It 'adds a routing address built from mailNickname' {
        $o = [pscustomobject]@{ mailNickname = 'jdoe'; sAMAccountName = 'jdoe2'; mail = 'jane@old.example.com'; targetAddress = $null; HomeMDB = $null; MoveStatus = $null }
        $r = Get-MigRoutingProposal -Object $o -Proxies @('SMTP:jane@old.example.com') -IsGroup $false -Change RoutingAddress -RoutingDomain 'contoso.mail.onmicrosoft.com'
        $r.Status | Should -Be 'READY'
        $r.Extra['NewAliases'] | Should -Be 'jdoe@contoso.mail.onmicrosoft.com'
    }
    It 'never points an on-premises mailbox at Microsoft 365' {
        $o = [pscustomobject]@{ mailNickname = 'pat'; mail = 'pat@old.example.com'; targetAddress = $null; HomeMDB = 'CN=DB01'; MoveStatus = $null }
        $r = Get-MigRoutingProposal -Object $o -Proxies @('SMTP:pat@old.example.com') -IsGroup $false -Change TargetAddress -RoutingDomain 'contoso.mail.onmicrosoft.com'
        $r.Status | Should -Be 'SKIP'
    }
    It 'only clears a Microsoft 365 targetAddress from on-premises mailboxes with no move in progress' -TestCases @(
        @{ Target = 'SMTP:pat@contoso.mail.onmicrosoft.com'; Mdb = 'CN=DB01'; Move = $null; Expected = 'READY' }
        @{ Target = 'SMTP:pat@contoso.mail.onmicrosoft.com'; Mdb = $null; Move = $null; Expected = 'SKIP' }
        @{ Target = 'SMTP:pat@contoso.mail.onmicrosoft.com'; Mdb = 'CN=DB01'; Move = '6'; Expected = 'SKIP' }
        @{ Target = 'SMTP:pat@partner.org'; Mdb = 'CN=DB01'; Move = $null; Expected = 'SKIP' }
        @{ Target = $null; Mdb = 'CN=DB01'; Move = $null; Expected = 'SKIP' }
    ) {
        $o = [pscustomobject]@{ mailNickname = 'pat'; mail = 'pat@old.example.com'; targetAddress = $Target; HomeMDB = $Mdb; MoveStatus = $Move }
        (Get-MigRoutingProposal -Object $o -Proxies @('SMTP:pat@old.example.com') -IsGroup $false -Change ClearTargetAddress).Status | Should -Be $Expected
    }
    It 'refuses a routing domain that is not *.onmicrosoft.com' {
        Connect-SmtpMigrationFakeDirectory -Objects @($script:John) | Out-Null
        { Invoke-SmtpMigrationPreflight -Change RoutingAddress -RoutingDomain 'contoso.com' -Targets @(Import-SmtpMigrationTargets -Identity 'jsmith') } | Should -Throw '*routing domain*'
    }
}

Describe 'Report helpers' {
    It 'builds an escaped name lookup filter with first/last name matching' {
        $f = Get-MigNameLookupFilter -Text 'Smith, J*ne'
        $f | Should -BeLike '*(givenName=J\2ane*)(sn=Smith*)*'
        $f | Should -BeLike '(&(objectCategory=person)(objectClass=user)(|*'
    }
    It 'looks up addresses exactly' {
        Get-MigNameLookupFilter -Text 'a@b.com' | Should -Be '(&(objectCategory=person)(objectClass=user)(|(mail=a@b.com)(userPrincipalName=a@b.com)(proxyAddresses=smtp:a@b.com)))'
    }
    It 'reads Exchange mailbox sizes' {
        ConvertTo-MigSizeMB '2 GB (2,147,483,648 bytes)' | Should -Be 2048
        ConvertTo-MigSizeMB $null | Should -Be ''
    }
    It 'decodes msExchRecipientTypeDetails and the address-policy flag from LDAP values' {
        InModuleScope SmtpMigration {
            $values = @{ objectclass = @('top', 'person', 'user'); msexchrecipienttypedetails = @([long]2147483648); msexchpoliciesexcluded = @('{26491cfc-9e50-4857-861b-0cb8df22b5d7}'); targetaddress = @('SMTP:x@t.mail.onmicrosoft.com') }
            $get = { param($n) $k = $n.ToLowerInvariant(); if ($values.ContainsKey($k)) { foreach ($v in $values[$k]) { $v } } }.GetNewClosure()
            $o = ConvertFrom-MigLdapValues -Get $get
            $o.RecipientTypeDetails | Should -Be 'RemoteUserMailbox'
            $o.AddressPolicyEnabled | Should -BeFalse
            $o.targetAddress | Should -Be 'SMTP:x@t.mail.onmicrosoft.com'
        }
    }
}

Describe 'Exchange server commands use the OnPrem prefix' {
    BeforeEach {
        InModuleScope SmtpMigration {
            $script:Fake = $null
            $script:OnPrem.Connected = $true
            $script:OnPrem.Server = 'exch01'
            function script:Get-OnPremRecipient { param($Identity, $ErrorAction) [pscustomobject]@{ Guid = 'g9'; DisplayName = 'Room'; PrimarySmtpAddress = 'r@x.org'; RecipientTypeDetails = 'RemoteUserMailbox' } }
        }
    }
    AfterEach { InModuleScope SmtpMigration { $script:OnPrem.Connected = $false } }

    It 'converts a synced (remote) mailbox with Set-RemoteMailbox on the Exchange server' {
        InModuleScope SmtpMigration {
            $info = Get-MigMailboxTypeInfo -Source OnPrem -Identity 'r@x.org'
            $info.Command | Should -Be 'Set-RemoteMailbox'
            Get-MigExCommandName -Source OnPrem -Name $info.Command | Should -Be 'Set-OnPremRemoteMailbox'
        }
    }
}

Describe 'Built-in self-test (same checks as the GUI button)' {
    BeforeAll {
        $app = Join-Path (Split-Path -Parent $PSScriptRoot) 'src\app'
        . (Join-Path $app 'Samples\DemoDirectory.ps1')
        . (Join-Path $app 'SelfTest\Invoke-SelfTest.ps1')
        $script:selfTest = @(Invoke-SmtpMigrationSelfTest)
    }
    It 'passes every self-test check' {
        $failures = @($script:selfTest | Where-Object { $_.Result -ne 'PASS' } | ForEach-Object { "$($_.Test): $($_.Detail)" })
        $failures | Should -BeNullOrEmpty
    }
}

Describe 'Domain discovery, pickers and sign-in suffixes (demo directory)' {
    BeforeAll {
        $appRoot = Join-Path (Split-Path -Parent $PSScriptRoot) 'src\app'
        . (Join-Path $appRoot 'Samples\DemoDirectory.ps1')
    }
    BeforeEach { Connect-SmtpMigrationDemo | Out-Null }

    It 'lists OUs as a tree, parents before children' {
        $ous = @(Get-SmtpMigrationOrganizationalUnits)
        $ous.Count | Should -BeGreaterThan 2
        $dns = @($ous | ForEach-Object { $_.DistinguishedName })
        $dns | Should -Contain 'OU=Demo,DC=demo,DC=local'
        $dns | Should -Contain 'OU=Staff,OU=Demo,DC=demo,DC=local'
        [array]::IndexOf($dns, 'OU=Demo,DC=demo,DC=local') | Should -BeLessThan ([array]::IndexOf($dns, 'OU=Staff,OU=Demo,DC=demo,DC=local'))
        ($ous | Where-Object Name -eq 'Staff').ParentDN | Should -Be 'OU=Demo,DC=demo,DC=local'
    }

    It 'searches groups by part of the name' {
        @(Find-SmtpMigrationGroups -Text 'sal').Count | Should -BeGreaterThan 0
        @(Find-SmtpMigrationGroups -Text 'no-such-group-xyz').Count | Should -Be 0
        @(Find-SmtpMigrationGroups).Count | Should -BeGreaterThan 0
    }

    It 'finds the domain, sign-in suffixes and email domains in use' {
        $i = Get-SmtpMigrationDomainInfo
        $i.UpnSuffixes | Should -Contain 'corp.local'
        @($i.MailDomains | ForEach-Object { $_.Domain }) | Should -Contain 'old.example.com'
        $i.SuggestedOldDomain | Should -Be 'old.example.com'
    }

    It 'validates suffix names' {
        Test-MigUpnSuffixText 'new.example.org' | Should -BeTrue
        Test-MigUpnSuffixText 'bad_domain' | Should -BeFalse
        Test-MigUpnSuffixText 'x' | Should -BeFalse
    }

    It 'adds a suffix only after ADD, saves a backup, and undoes it' {
        $out = Join-Path $TestDrive 'suffix'
        { Add-SmtpMigrationUpnSuffix -Suffix 'added.example.org' -Confirmation 'add' -OutputRoot $out } | Should -Throw '*ADD*'
        (Get-SmtpMigrationDomainInfo).UpnSuffixes | Should -Not -Contain 'added.example.org'
        $r = Add-SmtpMigrationUpnSuffix -Suffix 'Added.Example.org' -Confirmation 'ADD' -OutputRoot $out
        Test-Path $r.BackupJson | Should -BeTrue
        (Get-SmtpMigrationDomainInfo).UpnSuffixes | Should -Contain 'added.example.org'
        { Add-SmtpMigrationUpnSuffix -Suffix 'added.example.org' -Confirmation 'ADD' -OutputRoot $out } | Should -Throw '*already*'

        $plan = @(Get-SmtpMigrationRollbackPlan -BackupPath $r.BackupJson)
        $plan.Count | Should -Be 1
        $plan[0].Status | Should -Be 'RESTORE'
        $res = @(Invoke-SmtpMigrationRollback -RollbackPlan $plan -Confirmation 'ROLLBACK')
        $res[0].Result | Should -Be 'RESTORED'
        (Get-SmtpMigrationDomainInfo).UpnSuffixes | Should -Not -Contain 'added.example.org'
    }

    It 'refuses to remove a suffix that an account still uses' {
        $out = Join-Path $TestDrive 'inuse'
        $r = Add-SmtpMigrationUpnSuffix -Suffix 'busy.example.org' -Confirmation 'ADD' -OutputRoot $out
        $user = @(Get-SmtpMigrationFakeObject | Where-Object { $_.ObjectClass -eq 'user' -and $_.Directory -eq 'AD' })[0]
        Set-SmtpMigrationFakeObjectValue -ObjectGUID $user.ObjectGUID -Property UserPrincipalName -Value "$($user.sAMAccountName)@busy.example.org"
        $plan = @(Get-SmtpMigrationRollbackPlan -BackupPath $r.BackupJson)
        $plan[0].Status | Should -Be 'BLOCKED'
    }
}
