#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
    1.2.0: the three fixes in How to fix. A different address for a row (no CSV edit), removing the
    clashing address from the other object, and deleting a duplicate contact; each write with its
    backup, word, re-check, verify and undo. Everything runs against the in-memory demo directory.
#>

BeforeAll {
    $root = Join-Path (Split-Path -Parent $PSScriptRoot) 'src\app'
    Get-Module SmtpMigration | Remove-Module -Force
    Import-Module (Join-Path $root 'SmtpMigration\SmtpMigration.psd1') -Force
    . (Join-Path $root 'Samples\DemoDirectory.ps1')

    function Connect-FixDemo {
        Connect-SmtpMigrationDemo | Out-Null
        Connect-SmtpMigrationDemoCloud | Out-Null
    }
    function Invoke-FixCheck([string[]]$Who, [hashtable]$Choices) {
        $targets = @(Import-SmtpMigrationTargets -Identity $Who)
        if ($Choices) { $targets = @(Add-SmtpMigrationAddressChoices -Targets $targets -Choices $Choices) }
        Invoke-SmtpMigrationPreflight -Targets $targets -OldDomain 'old.example.com' -NewDomain 'new.example.gov'
    }
    function Get-Row($Check, [string]$Who) { @($Check.Plan | Where-Object { $_.InputIdentifier -eq $Who })[0] }
    function Get-Fake([string]$Sam, [string]$Directory = 'AD') { @(Get-SmtpMigrationFakeObject | Where-Object { $_.sAMAccountName -eq $Sam -and $_.Directory -eq $Directory })[0] }
    function Get-Writes { (Get-Module SmtpMigration).Invoke({ $script:Fake.WriteCount }) }
    function Add-KimClash {
        # kim@old.example.com wants kim@new.example.gov, which a group holds as one of its other addresses.
        Add-SmtpMigrationFakeObject (New-SmtpMigrationFakeObject -Type User -SamAccountName 'kim' -Name 'Kim Lee' -UserPrincipalName 'kim@corp.local' -Mail 'kim@old.example.com' -ProxyAddresses @('SMTP:kim@old.example.com'))
        Add-SmtpMigrationFakeObject (New-SmtpMigrationFakeObject -Type Group -SamAccountName 'kimlist' -Name 'Kim List' -Mail 'kimlist@new.example.gov' -ProxyAddresses @('SMTP:kimlist@new.example.gov', 'smtp:kim@new.example.gov', 'X500:/o=Org/cn=kimlist'))
    }
}

Describe 'Use a different address' {
    BeforeEach { Connect-FixDemo }

    It 'accepts a free address and changes nothing' {
        $row = Get-Row (Invoke-FixCheck @('bwalker')) 'bwalker'
        $before = Get-Writes
        $r = Test-SmtpMigrationNewAddress -Row $row -Address ' benjamin.walker@new.example.gov '
        $r.Ok | Should -BeTrue
        $r.Address | Should -Be 'benjamin.walker@new.example.gov'
        Get-Writes | Should -Be $before
    }

    It 'refuses <Address> because <Why>' -TestCases @(
        @{ Address = 'ben.walker@new.example.gov'; Why = 'it is taken'; Text = 'already taken' }
        @{ Address = 'ben walker@new.example.gov'; Why = 'it has a space'; Text = 'not a valid' }
        @{ Address = 'smtp:ben@new.example.gov'; Why = 'it has a prefix'; Text = 'not a valid' }
        @{ Address = 'ben@'; Why = 'it has no domain'; Text = 'not a valid' }
        @{ Address = 'ben@elsewhere.example.net'; Why = 'the domain is not accepted'; Text = 'not an accepted domain' }
        @{ Address = 'ben.walker@old.example.com'; Why = 'it is the current address'; Text = 'already the main address' }
        @{ Address = ''; Why = 'it is empty'; Text = 'Type the address' }
    ) {
        $row = Get-Row (Invoke-FixCheck @('bwalker')) 'bwalker'
        $r = Test-SmtpMigrationNewAddress -Row $row -Address $Address
        $r.Ok | Should -BeFalse
        $r.Reason | Should -Match ([regex]::Escape($Text))
    }

    It 'names who holds a taken address' {
        $row = Get-Row (Invoke-FixCheck @('bwalker')) 'bwalker'
        $r = Test-SmtpMigrationNewAddress -Row $row -Address 'ben.walker@new.example.gov'
        ($r.Owners -join ' ') | Should -Match 'External Ben'
    }

    It 'refuses an address another ready row of the same check will get' {
        $check = Invoke-FixCheck @('bwalker', 'jsmith')
        $r = Test-SmtpMigrationNewAddress -Row (Get-Row $check 'bwalker') -Address 'john.smith@new.example.gov' -Plan @($check.Plan)
        $r.Ok | Should -BeFalse
        ($r.Owners -join ' ') | Should -Match 'jsmith'
    }

    It 'puts a chosen address into a copy of the row only' {
        $targets = @(Import-SmtpMigrationTargets -Identity @('bwalker', 'jsmith'))
        $out = @(Add-SmtpMigrationAddressChoices -Targets $targets -Choices @{ 'BWalker' = 'benjamin.walker@new.example.gov' })
        $out.Count | Should -Be 2
        $b = @($out | Where-Object { $_.NewEmailAddress })[0]
        $b.NewEmailAddress | Should -Be 'benjamin.walker@new.example.gov'
        $b.AddressChosenInApp | Should -Be 'Yes'
        @($targets | Where-Object { $_.PSObject.Properties['NewEmailAddress'] }).Count | Should -Be 0
    }

    It 'lets the row go ahead with the chosen address on the next check, without writing' {
        $before = Get-Writes
        $row = Get-Row (Invoke-FixCheck @('bwalker') @{ bwalker = 'benjamin.walker@new.example.gov' }) 'bwalker'
        $row.Status | Should -Be 'READY'
        $row.ProposedPrimarySMTP | Should -Be 'benjamin.walker@new.example.gov'
        $row.Reason | Should -Match 'chosen in How to fix'
        Get-Writes | Should -Be $before
    }

    It 'leaves off the extra addresses something else already holds' {
        Add-SmtpMigrationFakeObject (New-SmtpMigrationFakeObject -Type User -SamAccountName 'robin' -Name 'Robin Hart' -Mail 'robin@old.example.com' -ProxyAddresses @('SMTP:robin@old.example.com', 'smtp:rhart@old.example.com'))
        Add-SmtpMigrationFakeObject (New-SmtpMigrationFakeObject -Type Contact -SamAccountName 'c-rhart' -Name 'R Hart' -Mail 'rhart@new.example.gov' -ProxyAddresses @('SMTP:rhart@new.example.gov'))
        (Get-Row (Invoke-FixCheck @('robin')) 'robin').Status | Should -Be 'SKIP'
        $row = Get-Row (Invoke-FixCheck @('robin') @{ robin = 'robin.hart@new.example.gov' }) 'robin'
        $row.Status | Should -Be 'READY'
        $row.NewAliases | Should -Not -Match 'rhart@new'
        $row.Reason | Should -Match 'rhart@new.example.gov'
    }

    It 'still skips a chosen address that is taken' {
        $row = Get-Row (Invoke-FixCheck @('bwalker') @{ bwalker = 'mary.jones@new.example.gov' }) 'bwalker'
        $row.Status | Should -Be 'SKIP'
    }
}

Describe 'Remove the clashing address from the other object' {
    BeforeEach { Connect-FixDemo; Add-KimClash; $script:out = Join-Path $TestDrive ([guid]::NewGuid().ToString('N')) }

    It 'finds the holder with what How to fix needs to act on it' {
        $row = Get-Row (Invoke-FixCheck @('kim')) 'kim'
        $row.Status | Should -Be 'SKIP'
        $c = @(Get-SmtpMigrationFixCandidates -Row $row -Action ShowOwner)[0]
        $c.Name | Should -Be 'Kim List'
        $c.ObjectGUID | Should -Be (Get-Fake 'kimlist').ObjectGUID
        $c.Directory | Should -Be 'AD'
        $c.Address | Should -Be 'kim@new.example.gov'
    }

    It 'previews the change without writing' {
        $row = Get-Row (Invoke-FixCheck @('kim')) 'kim'
        $before = Get-Writes
        $p = Get-SmtpMigrationOwnerFixPlan -Row $row -ObjectGUID (Get-Fake 'kimlist').ObjectGUID -Directory AD -Address 'kim@new.example.gov' -Action RemoveAddress
        $p.Status | Should -Be 'READY'
        $p.Holds | Should -Be 'Other address'
        @($p.AfterProxyAddresses) | Should -Not -Contain 'smtp:kim@new.example.gov'
        @($p.AfterProxyAddresses).Count | Should -Be 2
        Get-Writes | Should -Be $before
    }

    It 'blocks <Case>' -TestCases @(
        @{ Case = 'the main address of a contact'; Sam = 'contact-bw'; Dir = 'AD'; Address = 'ben.walker@new.example.gov'; Text = 'main address' }
        @{ Case = 'an object synced from AD'; Sam = 'jsmith'; Dir = 'EXO'; Address = 'jsmith@old.example.com'; Text = 'synced' }
        @{ Case = 'an address it no longer has'; Sam = 'kimlist'; Dir = 'AD'; Address = 'nobody@new.example.gov'; Text = 'no longer has' }
        @{ Case = 'a sign-in name'; Sam = 'ckerr'; Dir = 'AD'; Address = 'ckerr@new.example.gov'; Text = 'sign-in name' }
    ) {
        $row = Get-Row (Invoke-FixCheck @('kim')) 'kim'
        $p = Get-SmtpMigrationOwnerFixPlan -Row $row -ObjectGUID (Get-Fake $Sam $Dir).ObjectGUID -Directory $Dir -Address $Address -Action RemoveAddress
        $p.Status | Should -Be 'BLOCKED'
        $p.Reason | Should -Match ([regex]::Escape($Text))
    }

    It 'blocks the row''s own account' {
        $row = Get-Row (Invoke-FixCheck @('kim')) 'kim'
        $p = Get-SmtpMigrationOwnerFixPlan -Row $row -ObjectGUID $row.ObjectGUID -Directory AD -Address 'kim@old.example.com' -Action RemoveAddress
        $p.Status | Should -Be 'BLOCKED'
    }

    It 'needs APPLY and writes nothing without it' {
        $row = Get-Row (Invoke-FixCheck @('kim')) 'kim'
        $p = Get-SmtpMigrationOwnerFixPlan -Row $row -ObjectGUID (Get-Fake 'kimlist').ObjectGUID -Directory AD -Address 'kim@new.example.gov' -Action RemoveAddress
        $before = Get-Writes
        { Invoke-SmtpMigrationOwnerFix -Plan @($p) -Confirmation 'apply' -OutputRoot $script:out } | Should -Throw '*APPLY*'
        { Invoke-SmtpMigrationOwnerFix -Plan @($p) -Confirmation 'DELETE' -OutputRoot $script:out } | Should -Throw '*APPLY*'
        Get-Writes | Should -Be $before
        Test-Path $script:out | Should -BeFalse
    }

    It 'saves a backup, removes only that address and lets the row go ahead' {
        $row = Get-Row (Invoke-FixCheck @('kim')) 'kim'
        $p = Get-SmtpMigrationOwnerFixPlan -Row $row -ObjectGUID (Get-Fake 'kimlist').ObjectGUID -Directory AD -Address 'kim@new.example.gov' -Action RemoveAddress
        $done = Invoke-SmtpMigrationOwnerFix -Plan @($p) -Confirmation 'APPLY' -OutputRoot $script:out
        @($done.Results)[0].Result | Should -Be 'SUCCESS'
        $doc = Get-Content -LiteralPath $done.Paths.BackupJson -Raw | ConvertFrom-Json
        $doc.Kind | Should -Be 'FixRemoveAddress'
        @($doc.Objects)[0].Address | Should -Be 'kim@new.example.gov'
        @(@($doc.Objects)[0].ProxyAddresses) | Should -Contain 'smtp:kim@new.example.gov'
        Test-Path -LiteralPath $done.Paths.ResultsCsv | Should -BeTrue
        $list = Get-Fake 'kimlist'
        @($list.proxyAddresses) | Should -Not -Contain 'smtp:kim@new.example.gov'
        @($list.proxyAddresses) | Should -Contain 'SMTP:kimlist@new.example.gov'
        @($list.proxyAddresses) | Should -Contain 'X500:/o=Org/cn=kimlist'
        $list.mail | Should -Be 'kimlist@new.example.gov'
        (Get-Row (Invoke-FixCheck @('kim')) 'kim').Status | Should -Be 'READY'
    }

    It 'writes nothing when the object changed after the preview' {
        $row = Get-Row (Invoke-FixCheck @('kim')) 'kim'
        $guid = (Get-Fake 'kimlist').ObjectGUID
        $p = Get-SmtpMigrationOwnerFixPlan -Row $row -ObjectGUID $guid -Directory AD -Address 'kim@new.example.gov' -Action RemoveAddress
        Set-SmtpMigrationFakeObjectValue -ObjectGUID $guid -Property proxyAddresses -Value ([string[]]@('SMTP:kimlist@new.example.gov', 'smtp:kim@new.example.gov', 'smtp:extra@new.example.gov'))
        $before = Get-Writes
        $r = @((Invoke-SmtpMigrationOwnerFix -Plan @($p) -Confirmation 'APPLY' -OutputRoot $script:out).Results)[0]
        $r.Result | Should -Be 'FAILED'
        $r.PartialChange | Should -Be 'No'
        $r.Error | Should -Match 'changed after the preview'
        Get-Writes | Should -Be $before
    }

    It 'says a failed write may have changed something' {
        $row = Get-Row (Invoke-FixCheck @('kim')) 'kim'
        $guid = (Get-Fake 'kimlist').ObjectGUID
        $p = Get-SmtpMigrationOwnerFixPlan -Row $row -ObjectGUID $guid -Directory AD -Address 'kim@new.example.gov' -Action RemoveAddress
        Set-SmtpMigrationFakeFailure -ObjectGUID $guid -Stage Proxy
        $r = @((Invoke-SmtpMigrationOwnerFix -Plan @($p) -Confirmation 'APPLY' -OutputRoot $script:out).Results)[0]
        $r.Result | Should -Be 'FAILED'
        $r.PartialChange | Should -Match 'POSSIBLY'
    }

    It 'puts the address back on undo' {
        $row = Get-Row (Invoke-FixCheck @('kim')) 'kim'
        $guid = (Get-Fake 'kimlist').ObjectGUID
        $p = Get-SmtpMigrationOwnerFixPlan -Row $row -ObjectGUID $guid -Directory AD -Address 'kim@new.example.gov' -Action RemoveAddress
        $done = Invoke-SmtpMigrationOwnerFix -Plan @($p) -Confirmation 'APPLY' -OutputRoot $script:out
        $undo = @(Get-SmtpMigrationRollbackPlan -BackupPath $done.Paths.BackupJson)
        $undo.Count | Should -Be 1
        $undo[0].Status | Should -Be 'RESTORE'
        $undo[0].Kind | Should -Be 'FixRemoveAddress'
        { Invoke-SmtpMigrationRollback -RollbackPlan $undo -Confirmation 'APPLY' } | Should -Throw '*ROLLBACK*'
        $res = @(Invoke-SmtpMigrationRollback -RollbackPlan $undo -Confirmation 'ROLLBACK')
        $res[0].Result | Should -Be 'RESTORED'
        @((Get-Fake 'kimlist').proxyAddresses) | Should -Contain 'smtp:kim@new.example.gov'
        (@(Get-SmtpMigrationRollbackPlan -BackupPath $done.Paths.BackupJson))[0].Status | Should -Be 'UNCHANGED'
    }

    It 'will not put the address back once kim has it' {
        $row = Get-Row (Invoke-FixCheck @('kim')) 'kim'
        $p = Get-SmtpMigrationOwnerFixPlan -Row $row -ObjectGUID (Get-Fake 'kimlist').ObjectGUID -Directory AD -Address 'kim@new.example.gov' -Action RemoveAddress
        $done = Invoke-SmtpMigrationOwnerFix -Plan @($p) -Confirmation 'APPLY' -OutputRoot $script:out
        Set-SmtpMigrationFakeObjectValue -ObjectGUID (Get-Fake 'kim').ObjectGUID -Property proxyAddresses -Value ([string[]]@('SMTP:kim@new.example.gov', 'smtp:kim@old.example.com'))
        $undo = @(Get-SmtpMigrationRollbackPlan -BackupPath $done.Paths.BackupJson)
        $undo[0].Status | Should -Be 'BLOCKED'
        @(Invoke-SmtpMigrationRollback -RollbackPlan $undo -Confirmation 'ROLLBACK').Count | Should -Be 0
    }

    It 'shows up in the run history with its own label' {
        $row = Get-Row (Invoke-FixCheck @('kim')) 'kim'
        $p = Get-SmtpMigrationOwnerFixPlan -Row $row -ObjectGUID (Get-Fake 'kimlist').ObjectGUID -Directory AD -Address 'kim@new.example.gov' -Action RemoveAddress
        Invoke-SmtpMigrationOwnerFix -Plan @($p) -Confirmation 'APPLY' -OutputRoot $script:out | Out-Null
        $h = @(Get-SmtpMigrationRunHistory -Root $script:out)[0]
        $h.Type | Should -Be 'Address removed (How to fix)'
        $h.Where | Should -Be 'Demo'
        $h.Changed | Should -Be '1'
    }

    It 'removes the address from a cloud mail contact' {
        Add-SmtpMigrationFakeObject (New-SmtpMigrationFakeObject -Directory EXO -Type Contact -SamAccountName 'ext-kim' -Name 'Kim (external)' -ProxyAddresses @('SMTP:kim.lee@partner.example.org', 'smtp:kim@new.example.gov'))
        $row = Get-Row (Invoke-FixCheck @('kim')) 'kim'
        $guid = (Get-Fake 'ext-kim' 'EXO').ObjectGUID
        $p = Get-SmtpMigrationOwnerFixPlan -Row $row -ObjectGUID $guid -Directory EXO -Address 'kim@new.example.gov' -Action RemoveAddress
        $p.Status | Should -Be 'READY'
        @((Invoke-SmtpMigrationOwnerFix -Plan @($p) -Confirmation 'APPLY' -OutputRoot $script:out).Results)[0].Result | Should -Be 'SUCCESS'
        @((Get-Fake 'ext-kim' 'EXO').proxyAddresses) | Should -Not -Contain 'smtp:kim@new.example.gov'
    }
}

Describe 'Delete a duplicate contact' {
    BeforeEach {
        Connect-FixDemo
        $script:out = Join-Path $TestDrive ([guid]::NewGuid().ToString('N'))
        $script:contact = (Get-Fake 'contact-bw').ObjectGUID
        Add-SmtpMigrationFakeGroupMember -GroupGUID (Get-Fake 'sales').ObjectGUID -MemberGUID $script:contact
        $script:row = Get-Row (Invoke-FixCheck @('bwalker')) 'bwalker'
    }

    It 'previews the delete with the groups it is in, without writing' {
        $before = Get-Writes
        $p = Get-SmtpMigrationOwnerFixPlan -Row $script:row -ObjectGUID $script:contact -Directory AD -Address 'ben.walker@new.example.gov' -Action DeleteContact
        $p.Status | Should -Be 'READY'
        @($p.Groups) | Should -Contain 'Sales Team'
        Get-Writes | Should -Be $before
    }

    It 'deletes only contacts' {
        Add-KimClash
        $kimRow = Get-Row (Invoke-FixCheck @('kim')) 'kim'
        $p = Get-SmtpMigrationOwnerFixPlan -Row $kimRow -ObjectGUID (Get-Fake 'kimlist').ObjectGUID -Directory AD -Address 'kim@new.example.gov' -Action DeleteContact
        $p.Status | Should -Be 'BLOCKED'
        $p.Reason | Should -Match 'Only a contact'
    }

    It 'needs DELETE, not APPLY' {
        $p = Get-SmtpMigrationOwnerFixPlan -Row $script:row -ObjectGUID $script:contact -Directory AD -Address 'ben.walker@new.example.gov' -Action DeleteContact
        { Invoke-SmtpMigrationOwnerFix -Plan @($p) -Confirmation 'APPLY' -OutputRoot $script:out } | Should -Throw '*DELETE*'
        (Get-Fake 'contact-bw') | Should -Not -BeNullOrEmpty
    }

    It 'saves the contact, deletes it and lets the row go ahead' {
        $p = Get-SmtpMigrationOwnerFixPlan -Row $script:row -ObjectGUID $script:contact -Directory AD -Address 'ben.walker@new.example.gov' -Action DeleteContact
        $done = Invoke-SmtpMigrationOwnerFix -Plan @($p) -Confirmation 'DELETE' -OutputRoot $script:out
        @($done.Results)[0].Result | Should -Be 'SUCCESS'
        (Get-Fake 'contact-bw') | Should -BeNullOrEmpty
        $doc = Get-Content -LiteralPath $done.Paths.BackupJson -Raw | ConvertFrom-Json
        $doc.Kind | Should -Be 'FixDeleteContact'
        @($doc.Objects)[0].Contact.Object.Name | Should -Be 'External Ben'
        @(@($doc.Objects)[0].Contact.Groups)[0].Name | Should -Be 'Sales Team'
        (Get-Row (Invoke-FixCheck @('bwalker')) 'bwalker').Status | Should -Be 'READY'
    }

    It 'writes nothing when it is no longer as the preview saw it' {
        $p = Get-SmtpMigrationOwnerFixPlan -Row $script:row -ObjectGUID $script:contact -Directory AD -Address 'ben.walker@new.example.gov' -Action DeleteContact
        Set-SmtpMigrationFakeObjectValue -ObjectGUID $script:contact -Property mail -Value 'someone@new.example.gov'
        $r = @((Invoke-SmtpMigrationOwnerFix -Plan @($p) -Confirmation 'DELETE' -OutputRoot $script:out).Results)[0]
        $r.Result | Should -Be 'FAILED'
        $r.PartialChange | Should -Be 'No'
        (Get-Fake 'contact-bw') | Should -Not -BeNullOrEmpty
    }

    It 'makes the contact again on undo, with its addresses and groups' {
        $p = Get-SmtpMigrationOwnerFixPlan -Row $script:row -ObjectGUID $script:contact -Directory AD -Address 'ben.walker@new.example.gov' -Action DeleteContact
        $done = Invoke-SmtpMigrationOwnerFix -Plan @($p) -Confirmation 'DELETE' -OutputRoot $script:out
        $undo = @(Get-SmtpMigrationRollbackPlan -BackupPath $done.Paths.BackupJson)
        $undo[0].Status | Should -Be 'RESTORE'
        $undo[0].Note | Should -Match 'new object'
        $res = @(Invoke-SmtpMigrationRollback -RollbackPlan $undo -Confirmation 'ROLLBACK')
        $res[0].Result | Should -Be 'RESTORED'
        $back = Get-Fake 'contact-bw'
        $back.Name | Should -Be 'External Ben'
        @($back.proxyAddresses) | Should -Contain 'SMTP:ben.walker@new.example.gov'
        $back.ObjectGUID | Should -Not -Be $script:contact
        $res[0].ObjectGUID | Should -Be $back.ObjectGUID
        $groups = (Get-Module SmtpMigration).Invoke({ param($g) @(Get-MigContactGroups -ObjectGUID $g -Directory AD) }, $back.ObjectGUID)
        @($groups | ForEach-Object { $_.Name }) | Should -Contain 'Sales Team'
    }

    It 'will not make the contact again once its address is used' {
        $p = Get-SmtpMigrationOwnerFixPlan -Row $script:row -ObjectGUID $script:contact -Directory AD -Address 'ben.walker@new.example.gov' -Action DeleteContact
        $done = Invoke-SmtpMigrationOwnerFix -Plan @($p) -Confirmation 'DELETE' -OutputRoot $script:out
        Set-SmtpMigrationFakeObjectValue -ObjectGUID (Get-Fake 'bwalker').ObjectGUID -Property proxyAddresses -Value ([string[]]@('SMTP:ben.walker@new.example.gov', 'smtp:ben.walker@old.example.com'))
        $undo = @(Get-SmtpMigrationRollbackPlan -BackupPath $done.Paths.BackupJson)
        $undo[0].Status | Should -Be 'BLOCKED'
        $undo[0].Note | Should -Match 'used by something else'
    }

    It 'deletes a cloud mail contact' {
        Add-SmtpMigrationFakeObject (New-SmtpMigrationFakeObject -Directory EXO -Type Contact -SamAccountName 'ext-ben' -Name 'Ben (partner)' -ProxyAddresses @('SMTP:ben.walker@new.example.gov'))
        $guid = (Get-Fake 'ext-ben' 'EXO').ObjectGUID
        $p = Get-SmtpMigrationOwnerFixPlan -Row $script:row -ObjectGUID $guid -Directory EXO -Address 'ben.walker@new.example.gov' -Action DeleteContact
        $p.Status | Should -Be 'READY'
        $done = Invoke-SmtpMigrationOwnerFix -Plan @($p) -Confirmation 'DELETE' -OutputRoot $script:out
        @($done.Results)[0].Result | Should -Be 'SUCCESS'
        (Get-Fake 'ext-ben' 'EXO') | Should -BeNullOrEmpty
        (@(Get-SmtpMigrationRunHistory -Root $script:out))[0].Type | Should -Be 'Contact deleted (How to fix)'
    }
}

Describe 'Remembered address choices' {
    It 'keeps one choice per entry, domains and directory, and removes it again' {
        $t = Set-SmtpMigrationAddressChoice -Text '' -Identifier 'bwalker' -Address 'benjamin.walker@new.example.gov' -OldDomain 'old.example.com' -NewDomain 'new.example.gov'
        $t = Set-SmtpMigrationAddressChoice -Text $t -Identifier 'BWalker' -Address 'ben.w@new.example.gov' -OldDomain 'old.example.com' -NewDomain 'new.example.gov'
        $t = Set-SmtpMigrationAddressChoice -Text $t -Identifier 'adoe' -Address 'alice@new.example.gov' -OldDomain 'old.example.com' -NewDomain 'new.example.gov'
        $map = Get-SmtpMigrationAddressChoiceMap -Text $t -OldDomain 'OLD.example.com' -NewDomain 'new.example.gov'
        $map.Count | Should -Be 2
        $map['bwalker'] | Should -Be 'ben.w@new.example.gov'
        (Get-SmtpMigrationAddressChoiceMap -Text $t -OldDomain 'other.example.com' -NewDomain 'new.example.gov').Count | Should -Be 0
        (Get-SmtpMigrationAddressChoiceMap -Text $t -OldDomain 'old.example.com' -NewDomain 'new.example.gov' -Directory EXO).Count | Should -Be 0
        $t = Set-SmtpMigrationAddressChoice -Text $t -Identifier 'adoe' -OldDomain 'old.example.com' -NewDomain 'new.example.gov' -Remove
        (Get-SmtpMigrationAddressChoiceMap -Text $t -OldDomain 'old.example.com' -NewDomain 'new.example.gov').Count | Should -Be 1
        Set-SmtpMigrationAddressChoice -Text $t -Identifier 'bwalker' -OldDomain 'old.example.com' -NewDomain 'new.example.gov' -Remove | Should -Be ''
    }

    It 'ignores text it cannot read' {
        (Get-SmtpMigrationAddressChoiceMap -Text 'not json' -OldDomain 'a.example.com' -NewDomain 'b.example.com').Count | Should -Be 0
        (Get-SmtpMigrationAddressChoiceMap -Text '' -OldDomain 'a.example.com' -NewDomain 'b.example.com').Count | Should -Be 0
    }
}
