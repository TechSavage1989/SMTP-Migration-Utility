#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
    The general announcement and the "old address keeps working" wording: one message for
    everyone, the same design as the user notice, sent one message per recipient and never
    twice, with nothing sent in the demo directory.
#>

BeforeAll {
    $root = Join-Path (Split-Path -Parent $PSScriptRoot) 'src\app'
    Get-Module SmtpMigration | Remove-Module -Force
    Import-Module (Join-Path $root 'SmtpMigration\SmtpMigration.psd1') -Force
    . (Join-Path $root 'Samples\DemoDirectory.ps1')
    $script:person = [pscustomobject]@{ Name = 'Jane Doe'; CurrentAddress = 'jane@old.example.com'; NewAddress = 'jane@new.example.org'; SignInChange = 'Your sign-in name does not change.' }
}

AfterAll { Set-SmtpMigrationNoticeOldAddressNote; Set-SmtpMigrationNoticeLogo }

Describe 'Old address wording' {
    AfterEach { Set-SmtpMigrationNoticeOldAddressNote }

    It 'gives nothing for None, and for a date or a count that is missing' {
        Format-SmtpMigrationOldAddressNote -Mode None | Should -Be ''
        Format-SmtpMigrationOldAddressNote -Mode Until | Should -Be ''
        Format-SmtpMigrationOldAddressNote -Mode For -Count 0 | Should -Be ''
    }

    It 'says no end date, until a date, or for a time' {
        Format-SmtpMigrationOldAddressNote -Mode Always | Should -Match 'no end date'
        $day = Get-Date -Year 2027 -Month 3 -Day 31
        Format-SmtpMigrationOldAddressNote -Mode Until -Until $day | Should -Match ([regex]::Escape('until ' + $day.ToString('dddd d MMMM yyyy')))
        Format-SmtpMigrationOldAddressNote -Mode For -Count 6 -Unit Months | Should -Match 'for 6 months after the change'
        Format-SmtpMigrationOldAddressNote -Mode For -Count 1 -Unit Weeks | Should -Match 'for 1 week after the change'
        Format-SmtpMigrationOldAddressNote -Mode For -Count 90 -Unit Days | Should -Match 'for 90 days after the change'
    }

    It 'replaces the general sentence in the user notice, in the text and in the HTML, and goes back' {
        $before = Get-SmtpMigrationUserNoticeText -Person $person
        $before.Body | Should -Match 'will still reach you'
        Set-SmtpMigrationNoticeOldAddressNote -Text (Format-SmtpMigrationOldAddressNote -Mode For -Count 3 -Unit Months)
        $n = Get-SmtpMigrationUserNoticeText -Person $person
        $n.Body | Should -Match 'keeps working for 3 months after the change'
        $n.Html | Should -Match 'keeps working for 3 months after the change'
        $n.Body | Should -Not -Match 'will still reach you'
        Set-SmtpMigrationNoticeOldAddressNote
        (Get-SmtpMigrationUserNoticeText -Person $person).Body | Should -Match 'will still reach you'
    }

    It 'escapes the wording in the HTML' {
        Set-SmtpMigrationNoticeOldAddressNote -Text 'Works <b>for now</b> & later'
        (Get-SmtpMigrationUserNoticeText -Person $person).Html | Should -Match 'Works &lt;b&gt;for now&lt;/b&gt; &amp; later'
    }
}

Describe 'Announcement text' {
    AfterEach { Set-SmtpMigrationNoticeOldAddressNote }

    It 'names the domains, not a person, in the text and in the designed email' {
        $a = Get-SmtpMigrationAnnouncementText -OldDomain 'old.example.com' -NewDomain 'new.example.org' -ChangeDate 'Monday 14 December' -Organization 'Example Org' -Contact 'the help desk'
        $a.Subject | Should -Be 'Our email addresses are changing on Monday 14 December'
        $a.Body | Should -Match 'end in @old\.example\.com will end in @new\.example\.org'
        $a.Body | Should -Match 'contact the help desk'
        $a.Html | Should -Match '^<!DOCTYPE html>'
        $a.Html | Should -Match 'Our email addresses are changing'
        $a.Html | Should -Match '@new\.example\.org'
        $a.Html | Should -Not -Match '\{\{'
        $a.Html | Should -Not -Match 'Hello ,'
        $a.Html | Should -Not -Match '<script|https?://'
    }

    It 'says soon without a date' {
        (Get-SmtpMigrationAnnouncementText -OldDomain 'old.example.com' -NewDomain 'new.example.org').Subject | Should -Be 'Our email addresses are changing soon'
    }

    It 'mentions the sign-in and the personal notice only when asked' {
        $plain = Get-SmtpMigrationAnnouncementText -OldDomain 'old.example.com' -NewDomain 'new.example.org'
        $plain.Body | Should -Not -Match 'sign in'
        $plain.Body | Should -Not -Match 'separate message'
        $same = Get-SmtpMigrationAnnouncementText -OldDomain 'old.example.com' -NewDomain 'new.example.org' -SignIn Same -PersonalNoticeFollows
        $same.Body | Should -Match 'How you sign in does not change'
        $same.Body | Should -Match 'separate message'
        $same.Html | Should -Match 'separate message'
        (Get-SmtpMigrationAnnouncementText -OldDomain 'old.example.com' -NewDomain 'new.example.org' -SignIn Changes).Body | Should -Match 'sign in with your new address'
    }

    It 'uses the chosen old-address wording' {
        Set-SmtpMigrationNoticeOldAddressNote -Text (Format-SmtpMigrationOldAddressNote -Mode Always)
        $a = Get-SmtpMigrationAnnouncementText -OldDomain 'old.example.com' -NewDomain 'new.example.org'
        $a.Body | Should -Match 'no end date'
        $a.Html | Should -Match 'no end date'
    }

    It 'escapes the organization and the contact' {
        $a = Get-SmtpMigrationAnnouncementText -OldDomain 'old.example.com' -NewDomain 'new.example.org' -Organization 'A <b> & Co' -Contact '<script>x</script>'
        $a.Html | Should -Not -Match '<script>'
        $a.Html | Should -Match 'A &lt;b&gt; &amp; Co'
    }
}

Describe 'Address list' {
    It 'splits, accepts "Name <address>", drops duplicates and reports what is not an address' {
        $r = ConvertTo-SmtpMigrationAddressList -Text "one@example.com; Two Person <two@example.org>`r`n# a comment`r`nbroken@`r`nONE@example.com, three@example.org"
        $r.Valid | Should -Be @('one@example.com', 'two@example.org', 'three@example.org')
        $r.Invalid | Should -Be @('broken@')
    }

    It 'gives empty lists for nothing' {
        $r = ConvertTo-SmtpMigrationAddressList -Text ''
        @($r.Valid).Count | Should -Be 0
        @($r.Invalid).Count | Should -Be 0
    }
}

Describe 'Announcement files' {
    It 'saves the page, the text, the recipients and Bcc drafts in chunks' {
        $a = Get-SmtpMigrationAnnouncementText -OldDomain 'old.example.com' -NewDomain 'new.example.org' -ChangeDate 'Monday'
        $to = @(1..5 | ForEach-Object { "user$_@example.com" })
        $s = Export-SmtpMigrationAnnouncement -Announcement $a -Recipients $to -OutputFolder $TestDrive -PerDraft 2
        $s.Count | Should -Be 5
        @($s.Drafts).Count | Should -Be 3
        Test-Path -LiteralPath $s.Html | Should -BeTrue
        @(Import-Csv -LiteralPath $s.RecipientsCsv).Count | Should -Be 5
        $first = [IO.File]::ReadAllText($s.Drafts[0])
        $first | Should -Match '(?m)^Bcc: user1@example\.com,\r?\n user2@example\.com\r?$'
        $first | Should -Not -Match '(?m)^To:'
        $first | Should -Match 'X-Unsent: 1'
        $first | Should -Match 'multipart/alternative'
        ([IO.File]::ReadAllText($s.Drafts[2])) | Should -Match '(?m)^Bcc: user5@example\.com\r?$'
    }

    It 'removes drafts of an earlier, longer list' {
        $a = Get-SmtpMigrationAnnouncementText -OldDomain 'old.example.com' -NewDomain 'new.example.org'
        Export-SmtpMigrationAnnouncement -Announcement $a -Recipients @('a@example.com', 'b@example.com', 'c@example.com') -OutputFolder $TestDrive -PerDraft 1 | Out-Null
        $s = Export-SmtpMigrationAnnouncement -Announcement $a -Recipients @('a@example.com') -OutputFolder $TestDrive -PerDraft 1
        @(Get-ChildItem -LiteralPath $s.Folder -Filter 'Announcement-*.eml').Count | Should -Be 1
    }
}

Describe 'Sending the announcement' {
    BeforeEach {
        Connect-SmtpMigrationDemo | Out-Null
        $script:a = Get-SmtpMigrationAnnouncementText -OldDomain 'old.example.com' -NewDomain 'new.example.org' -ChangeDate 'Monday'
        $script:log = Join-Path $TestDrive ("announce-{0}.csv" -f [Guid]::NewGuid().ToString('N'))
        Connect-SmtpMigrationMailSender | Out-Null
    }

    It 'refuses without the exact word SEND and sends nothing' {
        { Send-SmtpMigrationAnnouncement -Announcement $a -Recipients @('one@example.com') -Confirmation 'send' -LogPath $log } | Should -Throw '*not confirmed*'
        @(Get-SmtpMigrationFakeSentMail).Count | Should -Be 0
        Test-Path -LiteralPath $log | Should -BeFalse
    }

    It 'refuses when not signed in' {
        Disconnect-SmtpMigrationMailSender
        { Send-SmtpMigrationAnnouncement -Announcement $a -Recipients @('one@example.com') -Confirmation 'SEND' -LogPath $log } | Should -Throw '*Sign in*'
    }

    It 'sends one message per recipient, so nobody sees the others, and logs each' {
        $r = @(Send-SmtpMigrationAnnouncement -Announcement $a -Recipients @('one@example.com', 'two@example.org', 'ONE@example.com') -Confirmation 'SEND' -LogPath $log)
        $r.Count | Should -Be 2
        @($r | Where-Object { $_.Result -ne 'DEMO' }).Count | Should -Be 0
        $sent = @(Get-SmtpMigrationFakeSentMail)
        $sent.Count | Should -Be 2
        foreach ($m in $sent) { $m.To | Should -Not -Match ';'; $m.Subject | Should -Be $a.Subject; $m.Html | Should -Match '^<!DOCTYPE html>' }
        @(Get-SmtpMigrationNoticeSendLog -LogPath $log).Count | Should -Be 2
    }

    It 'never mails anyone twice: a second run sends only to the new address' {
        Send-SmtpMigrationAnnouncement -Announcement $a -Recipients @('one@example.com', 'two@example.org') -Confirmation 'SEND' -LogPath $log | Out-Null
        $again = @(Send-SmtpMigrationAnnouncement -Announcement $a -Recipients @('one@example.com', 'two@example.org', 'three@example.org') -Confirmation 'SEND' -LogPath $log)
        @($again | Where-Object { $_.Result -eq 'ALREADY SENT' }).Count | Should -Be 2
        @($again | Where-Object { $_.Result -eq 'DEMO' }).Count | Should -Be 1
        @(Get-SmtpMigrationFakeSentMail).Count | Should -Be 3
    }

    It 'stops when asked and says who is left' {
        $r = @(Send-SmtpMigrationAnnouncement -Announcement $a -Recipients @('one@example.com', 'two@example.org', 'three@example.org') -Confirmation 'SEND' -LogPath $log -MaxCount 1)
        @($r | Where-Object { $_.Result -eq 'DEMO' }).Count | Should -Be 1
        @($r | Where-Object { $_.Result -eq 'NOT SENT' }).Count | Should -Be 2
    }

    It 'sends a test marked as a test' {
        $t = Send-SmtpMigrationAnnouncementTest -Announcement $a -TestTo 'me@example.com' -RecipientCount 12
        $t.Result | Should -Be 'DEMO'
        $m = @(Get-SmtpMigrationFakeSentMail)[-1]
        $m.Subject | Should -Match '^\[TEST\] '
        $m.Body | Should -Match '12 recipient'
        $m.Html | Should -Match 'This is a test'
    }
}
