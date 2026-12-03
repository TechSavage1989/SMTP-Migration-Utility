#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
    The notice on outgoing mail (one Exchange Online mail flow rule): nothing without the exact
    word, a backup before every change, a re-check just before writing, a check afterwards, an
    undo from the backup, and never a rule the app did not create.
#>

BeforeAll {
    $root = Join-Path (Split-Path -Parent $PSScriptRoot) 'src\app'
    Get-Module SmtpMigration | Remove-Module -Force
    Import-Module (Join-Path $root 'SmtpMigration\SmtpMigration.psd1') -Force
    . (Join-Path $root 'Samples\DemoDirectory.ps1')
    function Get-Writes { InModuleScope SmtpMigration { $script:Fake.WriteCount } }
}

Describe 'Banner wording and settings' {
    It 'writes a default sentence with both domains and escapes typed text' {
        $b = Get-SmtpMigrationBannerHtml -NewDomain 'new.example.org' -OldDomain 'old.example.com'
        $b.Html | Should -Match 'Address change notice'
        $b.Html | Should -Match '@new\.example\.org'
        $b.Html | Should -Match '@old\.example\.com'
        $b.Html | Should -Not -Match '<script|https?://|<img'
        (Get-SmtpMigrationBannerHtml -NewDomain 'new.example.org' -Text 'Use <b>this</b> & that').Html | Should -Match 'Use &lt;b&gt;this&lt;/b&gt; &amp; that'
    }

    It 'is green unless another colour is chosen, and takes your own colour as a code only' {
        $green = Get-SmtpMigrationBannerHtml -NewDomain 'new.example.org'
        $green.Html | Should -Match 'bgcolor="#0f8a7a"'
        $green.Html | Should -Match 'bgcolor="#e6f6f3"'
        @(Get-SmtpMigrationBannerColors | ForEach-Object { $_.Name }) | Should -Be @('Green', 'Blue', 'Red', 'Orange', 'Yellow')
        foreach ($c in Get-SmtpMigrationBannerColors) {
            $h = (Get-SmtpMigrationBannerHtml -NewDomain 'new.example.org' -Color $c.Name).Html
            $h | Should -Match ('bgcolor="' + $c.Accent + '"')
            $h | Should -Match ('background-color:' + $c.Background + ';')
            $h.Length | Should -Be $green.Html.Length
        }
        $own = Get-SmtpMigrationBannerPalette -Color '#7A3FD1'
        $own.Name | Should -Be 'Custom'
        $own.Accent | Should -Be '#7a3fd1'
        $own.Background | Should -Be '#efe8f9'
        (Get-SmtpMigrationBannerPalette -Color '#C62828').Name | Should -Be 'Red'
        (Get-SmtpMigrationBannerPalette -Color '').Name | Should -Be 'Green'
        foreach ($bad in @('purple', '#12345', '#12345g', '7a3fd1', '#7a3fd1" onload="x', 'red;background:url(x)')) {
            { Get-SmtpMigrationBannerHtml -NewDomain 'new.example.org' -Color $bad } | Should -Throw '*not a colour*'
        }
    }

    It 'refuses a notice longer than Exchange allows' {
        { Get-SmtpMigrationBannerHtml -NewDomain 'new.example.org' -Text ('x' * 5000) } | Should -Throw '*5000*'
    }

    It 'aims at outside recipients only, from the new domain or from one group, and never repeats itself' {
        $s = Get-SmtpMigrationBannerSettings -NewDomain 'new.example.org' -OldDomain 'old.example.com'
        $s.SentToScope | Should -Be 'NotInOrganization'
        $s.SenderDomainIs | Should -Be @('new.example.org')
        @($s.FromMemberOf).Count | Should -Be 0
        $s.ApplyHtmlDisclaimerLocation | Should -Be 'Prepend'
        $s.ApplyHtmlDisclaimerFallbackAction | Should -Be 'Wrap'
        $s.ExceptIfSubjectOrBodyContainsWords | Should -Be @('Address change notice')
        $g = Get-SmtpMigrationBannerSettings -NewDomain 'new.example.org' -Scope Group -Group 'moved@new.example.org' -Location Bottom
        $g.FromMemberOf | Should -Be @('moved@new.example.org')
        @($g.SenderDomainIs).Count | Should -Be 0
        $g.ApplyHtmlDisclaimerLocation | Should -Be 'Append'
    }

    It 'needs a group for the group choice and an end after the start' {
        { Get-SmtpMigrationBannerSettings -NewDomain 'new.example.org' -Scope Group } | Should -Throw '*group*'
        { Get-SmtpMigrationBannerSettings -NewDomain 'new.example.org' -Start '2027-02-01' -End '2027-01-01' } | Should -Throw '*after*'
    }
}

Describe 'Banner rule in Exchange Online (demo)' {
    BeforeEach {
        Connect-SmtpMigrationDemo | Out-Null
        Connect-SmtpMigrationDemoCloud | Out-Null
        $script:folder = Join-Path $TestDrive ("banner-{0}" -f [Guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $folder | Out-Null
        $script:settings = Get-SmtpMigrationBannerSettings -NewDomain 'new.example.org' -OldDomain 'old.example.com'
    }

    It 'reads the colour back from a rule, and sees a change of colour alone' {
        Set-SmtpMigrationBannerRule -Settings (Get-SmtpMigrationBannerSettings -NewDomain 'new.example.org' -Color 'Orange') -Confirmation 'APPLY' -BackupFolder $folder | Out-Null
        $rule = Get-SmtpMigrationBannerRule
        $rule.Color | Should -Be 'Orange'
        $own = Get-SmtpMigrationBannerSettings -NewDomain 'new.example.org' -Color '#123abc'
        InModuleScope SmtpMigration -Parameters @{ A = $rule.Settings; B = $own } {
            param($A, $B)
            $same = $B.Clone(); $same.WhenChanged = $A.WhenChanged
            (Get-MigBannerStamp $A) | Should -Not -Be (Get-MigBannerStamp $same)
        }
        Set-SmtpMigrationBannerRule -Settings $own -Confirmation 'APPLY' -BackupFolder $folder -ExpectedStamp $rule.Stamp | Out-Null
        (Get-SmtpMigrationBannerRule).Color | Should -Be '#123abc'
    }

    It 'needs Exchange Online' {
        Connect-SmtpMigrationDemo | Out-Null
        { Get-SmtpMigrationBannerRule } | Should -Throw '*Exchange Online*'
    }

    It 'changes nothing without the exact word APPLY' {
        $before = Get-Writes
        { Set-SmtpMigrationBannerRule -Settings $settings -Confirmation 'apply' -BackupFolder $folder } | Should -Throw '*not confirmed*'
        Get-Writes | Should -Be $before
        Get-SmtpMigrationBannerRule | Should -BeNullOrEmpty
        @(Get-SmtpMigrationBannerBackups -Root $folder).Count | Should -Be 0
    }

    It 'creates the rule with a backup first, and reads it back' {
        $r = Set-SmtpMigrationBannerRule -Settings $settings -Confirmation 'APPLY' -BackupFolder $folder
        $r.Result | Should -Be 'CREATED'
        $r.Verified | Should -BeTrue
        Test-Path -LiteralPath $r.BackupPath | Should -BeTrue
        $rule = Get-SmtpMigrationBannerRule
        $rule.Ours | Should -BeTrue
        $rule.Location | Should -Be 'Top'
        $rule.Scope | Should -Be 'Domain'
        $rule.Domain | Should -Be 'new.example.org'
    }

    It 'refuses when the rule changed since it was looked at, and writes nothing' {
        Set-SmtpMigrationBannerRule -Settings $settings -Confirmation 'APPLY' -BackupFolder $folder | Out-Null
        $writes = Get-Writes
        { Set-SmtpMigrationBannerRule -Settings $settings -Confirmation 'APPLY' -BackupFolder $folder -ExpectedStamp '' } | Should -Throw '*changed since*'
        { Remove-SmtpMigrationBannerRule -Confirmation 'APPLY' -BackupFolder $folder -ExpectedStamp 'something else' } | Should -Throw '*changed since*'
        Get-Writes | Should -Be $writes
    }

    It 'updates, then undoes the update, then undoes the creation' {
        $made = Set-SmtpMigrationBannerRule -Settings $settings -Confirmation 'APPLY' -BackupFolder $folder
        $next = Get-SmtpMigrationBannerSettings -NewDomain 'new.example.org' -Scope Group -Group 'moved@new.example.org' -Location Bottom -Text 'New wording.'
        $changed = Set-SmtpMigrationBannerRule -Settings $next -Confirmation 'APPLY' -BackupFolder $folder -ExpectedStamp (Get-SmtpMigrationBannerRule).Stamp
        $changed.Result | Should -Be 'UPDATED'
        (Get-SmtpMigrationBannerRule).Scope | Should -Be 'Group'
        { Restore-SmtpMigrationBannerRule -BackupPath $changed.BackupPath -Confirmation 'rollback' } | Should -Throw '*not confirmed*'
        # The older change cannot be undone while a newer one is on top of it.
        { Restore-SmtpMigrationBannerRule -BackupPath $made.BackupPath -Confirmation 'ROLLBACK' } | Should -Throw '*no longer*'
        $back = Restore-SmtpMigrationBannerRule -BackupPath $changed.BackupPath -Confirmation 'ROLLBACK'
        $back.Result | Should -Be 'RESTORED'
        $rule = Get-SmtpMigrationBannerRule
        $rule.Scope | Should -Be 'Domain'
        $rule.Location | Should -Be 'Top'
        { Restore-SmtpMigrationBannerRule -BackupPath $changed.BackupPath -Confirmation 'ROLLBACK' } | Should -Throw '*already undone*'
        (Restore-SmtpMigrationBannerRule -BackupPath $made.BackupPath -Confirmation 'ROLLBACK').Result | Should -Be 'REMOVED'
        Get-SmtpMigrationBannerRule | Should -BeNullOrEmpty
    }

    It 'removes the rule with a backup, and puts it back from that backup' {
        Set-SmtpMigrationBannerRule -Settings $settings -Confirmation 'APPLY' -BackupFolder $folder | Out-Null
        $gone = Remove-SmtpMigrationBannerRule -Confirmation 'APPLY' -BackupFolder $folder -ExpectedStamp (Get-SmtpMigrationBannerRule).Stamp
        $gone.Result | Should -Be 'REMOVED'
        Get-SmtpMigrationBannerRule | Should -BeNullOrEmpty
        (Restore-SmtpMigrationBannerRule -BackupPath $gone.BackupPath -Confirmation 'ROLLBACK').Result | Should -Be 'RESTORED'
        (Get-SmtpMigrationBannerRule).Domain | Should -Be 'new.example.org'
        @(Get-SmtpMigrationBannerBackups -Root $folder).Count | Should -Be 2
    }

    It 'never touches a rule of the same name that the app did not create' {
        InModuleScope SmtpMigration {
            $script:Fake.TransportRules = @{}; $script:Fake.TransportRuleStamp = 0
            $script:Fake.TransportRules[$script:BannerRuleName] = @{ Name = $script:BannerRuleName; Comments = 'Made by hand'; SentToScope = 'NotInOrganization'; ApplyHtmlDisclaimerLocation = 'Append'; ApplyHtmlDisclaimerText = 'x'; ApplyHtmlDisclaimerFallbackAction = 'Wrap'; ExceptIfSubjectOrBodyContainsWords = @(); SenderDomainIs = @(); FromMemberOf = @(); ActivationDate = $null; ExpiryDate = $null; Enabled = $true; WhenChanged = 'by-hand' }
        }
        $rule = Get-SmtpMigrationBannerRule
        $rule.Ours | Should -BeFalse
        $writes = Get-Writes
        { Set-SmtpMigrationBannerRule -Settings $settings -Confirmation 'APPLY' -BackupFolder $folder -ExpectedStamp $rule.Stamp } | Should -Throw '*did not create*'
        { Remove-SmtpMigrationBannerRule -Confirmation 'APPLY' -BackupFolder $folder -ExpectedStamp $rule.Stamp } | Should -Throw '*not created by this app*'
        Get-Writes | Should -Be $writes
    }

    It 'keeps the backup when Exchange refuses the change' {
        InModuleScope SmtpMigration { $script:Fake.FailOn['banner|New'] = $true }
        { Set-SmtpMigrationBannerRule -Settings $settings -Confirmation 'APPLY' -BackupFolder $folder } | Should -Throw '*Simulated*'
        @(Get-SmtpMigrationBannerBackups -Root $folder).Count | Should -Be 1
        Get-SmtpMigrationBannerRule | Should -BeNullOrEmpty
    }
}

Describe 'Banner commands never wait on a hidden confirmation prompt' {
    It 'passes -Confirm:$false wherever Exchange would ask' {
        $text = [IO.File]::ReadAllText((Join-Path (Split-Path -Parent $PSScriptRoot) 'src\app\SmtpMigration\SmtpMigration.Banner.ps1'))
        foreach ($m in [regex]::Matches($text, '(?m)^.*\b(Set|Remove|Enable|Disable)-TransportRule\b.*$')) { $m.Value | Should -Match '-Confirm:\$false' }
    }
}
