#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
    Fix guidance, candidate lookups, reconciliation, custom reports and sync server detection.
    Everything runs against the in-memory demo directory.
#>

BeforeAll {
    $root = Join-Path (Split-Path -Parent $PSScriptRoot) 'src\app'
    Get-Module SmtpMigration | Remove-Module -Force
    Import-Module (Join-Path $root 'SmtpMigration\SmtpMigration.psd1') -Force
    . (Join-Path $root 'Samples\DemoDirectory.ps1')

    function Get-DemoPlan {
        Connect-SmtpMigrationDemo | Out-Null
        Connect-SmtpMigrationDemoCloud | Out-Null
        $targets = @(Import-SmtpMigrationTargets -Identity @($SmtpMigrationDemoIdentifiers -split "`r?`n"))
        Invoke-SmtpMigrationPreflight -Targets $targets -OldDomain 'old.example.com' -NewDomain 'new.example.gov'
    }
    function Get-PlanRow($Plan, [string]$Who) { @($Plan.Plan | Where-Object { $_.InputIdentifier -eq $Who })[0] }
}

Describe 'Fix guidance' {
    BeforeAll { $script:plan = Get-DemoPlan }

    It 'explains every row of the demo check with a title and at least one step' {
        foreach ($row in @($script:plan.Plan)) {
            $g = Get-SmtpMigrationFixGuidance -Row $row
            $g.Title | Should -Not -BeNullOrEmpty
            @($g.Steps).Count | Should -BeGreaterThan 0
            $g.Key | Should -Not -Be 'Other' -Because "the reason '$($row.Reason)' should have its own guidance"
        }
    }

    It 'recognises <Who> as <Key> with action "<Action>"' -TestCases @(
        @{ Who = 'bwalker'; Key = 'AddressInUse'; Action = 'ShowOwner' }
        @{ Who = 'mjones'; Key = 'AddressInUse'; Action = 'ShowOwner' }
        @{ Who = 'ckerr'; Key = 'AlreadyDone'; Action = '' }
        @{ Who = 'dprice'; Key = 'PrimaryCount'; Action = '' }
        @{ Who = 'legacy'; Key = 'OtherDomain'; Action = '' }
        @{ Who = 'Jane Smith'; Key = 'Ambiguous'; Action = 'PickAccount' }
        @{ Who = 'nobody'; Key = 'NotFound'; Action = 'CloseMatches' }
        @{ Who = 'jsmith'; Key = 'Ready'; Action = '' }
    ) {
        $g = Get-SmtpMigrationFixGuidance -Row (Get-PlanRow $script:plan $Who)
        $g.Key | Should -Be $Key
        $g.Action | Should -Be $Action
    }

    It 'keeps the full reason text' {
        $row = Get-PlanRow $script:plan 'bwalker'
        (Get-SmtpMigrationFixGuidance -Row $row).Reason | Should -Be $row.Reason
    }

    It 'copes with no row, a failed result and a successful result' {
        (Get-SmtpMigrationFixGuidance -Row $null).Key | Should -Be 'None'
        (Get-SmtpMigrationFixGuidance -Row ([pscustomobject]@{ Result = 'FAILED'; Error = 'Access is denied.' })).Key | Should -Be 'ApplyFailed'
        (Get-SmtpMigrationFixGuidance -Row ([pscustomobject]@{ Result = 'SUCCESS' })).Key | Should -Be 'Changed'
    }
}

Describe 'Fix candidates (read-only lookups)' {
    BeforeAll { $script:plan = Get-DemoPlan }

    It 'shows the contact that already has the wanted address' {
        $c = @(Get-SmtpMigrationFixCandidates -Row (Get-PlanRow $script:plan 'bwalker') -Action ShowOwner)
        $c.Count | Should -BeGreaterThan 0
        @($c | Where-Object { $_.Name -eq 'External Ben' }).Count | Should -Be 1
    }

    It 'shows a cloud-only owner when Exchange Online is connected' {
        $c = @(Get-SmtpMigrationFixCandidates -Row (Get-PlanRow $script:plan 'mjones') -Action ShowOwner)
        @($c | Where-Object { $_.Name -eq 'Mary Jones (shared)' }).Count | Should -Be 1
    }

    It 'lists both accounts for an ambiguous name' {
        $c = @(Get-SmtpMigrationFixCandidates -Row (Get-PlanRow $script:plan 'Jane Smith') -Action PickAccount)
        @($c | ForEach-Object { $_.SamAccountName } | Sort-Object) | Should -Be @('jsmith2', 'jsmith3')
    }

    It 'finds close matches from the words of a name that was not found' {
        $row = [pscustomobject]@{ Directory = 'AD'; InputIdentifier = 'jon smith'; Status = 'SKIP'; Reason = 'No matching user or group in Active Directory.' }
        $c = @(Get-SmtpMigrationFixCandidates -Row $row -Action CloseMatches)
        @($c | Where-Object { $_.SamAccountName -eq 'jsmith' }).Count | Should -Be 1
    }

    It 'returns nothing, without an error, when there is no match at all' {
        { Get-SmtpMigrationFixCandidates -Row (Get-PlanRow $script:plan 'nobody') -Action CloseMatches } | Should -Not -Throw
    }

    It 'never writes to the directory' {
        $before = (Get-SmtpMigrationFakeObject | ConvertTo-Json -Depth 4)
        Get-SmtpMigrationFixCandidates -Row (Get-PlanRow $script:plan 'bwalker') -Action ShowOwner | Out-Null
        Get-SmtpMigrationFixCandidates -Row (Get-PlanRow $script:plan 'Jane Smith') -Action PickAccount | Out-Null
        (Get-SmtpMigrationFakeObject | ConvertTo-Json -Depth 4) | Should -Be $before
    }
}

Describe 'Reconciliation (Active Directory compared with Exchange Online)' {
    BeforeEach {
        $script:plan = Get-DemoPlan
        $script:john = Get-PlanRow $script:plan 'jsmith'
    }

    It 'needs Exchange Online to be connected' {
        Connect-SmtpMigrationDemo | Out-Null
        { Get-SmtpMigrationReconciliation -Rows @($script:john) } | Should -Throw
    }

    It 'reports a match when Microsoft 365 shows the same addresses' {
        $r = @(Get-SmtpMigrationReconciliation -Rows @($script:john))
        $r.Count | Should -Be 1
        $r[0].Status | Should -Be 'OK'
        $r[0].AdPrimary | Should -Be 'john.smith@old.example.com'
    }

    It 'flags an account whose new address has not reached Microsoft 365' {
        $old = @(Get-SmtpMigrationFakeObject -ObjectGUID $script:john.ObjectGUID)[0]
        Set-SmtpMigrationFakeCloudView -ObjectGUID $script:john.ObjectGUID -Object $old
        Invoke-SmtpMigrationApply -Preflight $script:plan -Confirmation 'APPLY' | Out-Null
        $r = @(Get-SmtpMigrationReconciliation -Rows @($script:john))[0]
        $r.Status | Should -Be 'WARN'
        $r.AdPrimary | Should -Be $script:john.ProposedPrimarySMTP
        $r.CloudPrimary | Should -Be 'john.smith@old.example.com'
        $r.MissingInCloud | Should -Match ([regex]::Escape($script:john.ProposedPrimarySMTP))
    }

    It 'reports an account that Microsoft 365 does not have' {
        Set-SmtpMigrationFakeCloudView -ObjectGUID $script:john.ObjectGUID -Object $null
        @(Get-SmtpMigrationReconciliation -Rows @($script:john))[0].Status | Should -Be 'NOT FOUND'
    }

    It 'does not count onmicrosoft.com addresses as differences and skips rows without an object' {
        $rows = @($script:plan.Plan)
        $r = @(Get-SmtpMigrationReconciliation -Rows $rows)
        $r.Count | Should -Be @($rows | Where-Object { $_.ObjectGUID } | ForEach-Object { $_.ObjectGUID } | Select-Object -Unique).Count
        @($r | Where-Object { $_.Status -ne 'OK' }).Count | Should -Be 0
    }
}

Describe 'Custom reports' {
    BeforeAll {
        $script:plan = Get-DemoPlan
        $script:rows = @($script:plan.Plan)
        $script:out = Join-Path ([IO.Path]::GetTempPath()) ("smtpmig-report-" + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:out | Out-Null
    }
    AfterAll { Remove-Item -LiteralPath $script:out -Recurse -Force -ErrorAction SilentlyContinue }

    It 'lists the available columns' {
        $cols = @(Get-SmtpMigrationReportColumns -Rows $script:rows)
        $cols | Should -Contain 'Status'
        $cols | Should -Contain 'ProposedPrimarySMTP'
    }

    It 'filters by status and by text' {
        @(Select-SmtpMigrationReportRows -Rows $script:rows -Status @('READY') | Where-Object { $_.Status -ne 'READY' }).Count | Should -Be 0
        $hits = @(Select-SmtpMigrationReportRows -Rows $script:rows -Contains 'ben walker')
        $hits.Count | Should -Be 1
        $hits[0].InputIdentifier | Should -Be 'bwalker'
        @(Select-SmtpMigrationReportRows -Rows $script:rows -Status @() -Contains '').Count | Should -Be $script:rows.Count
    }

    It 'writes a CSV with only the chosen columns and rows' {
        $path = Join-Path $script:out 'ready.csv'
        $r = Export-SmtpMigrationCustomReport -Rows $script:rows -Path $path -Format Csv -Columns @('Name', 'ProposedPrimarySMTP', 'NoSuchColumn') -Status @('READY')
        $csv = @(Import-Csv -LiteralPath $path)
        $csv.Count | Should -Be $r.Rows
        $csv.Count | Should -Be @($script:rows | Where-Object { $_.Status -eq 'READY' }).Count
        @($csv[0].PSObject.Properties | ForEach-Object { $_.Name }) | Should -Be @('Name', 'ProposedPrimarySMTP')
    }

    It 'writes a header-only CSV when nothing matches' {
        $path = Join-Path $script:out 'none.csv'
        (Export-SmtpMigrationCustomReport -Rows $script:rows -Path $path -Columns @('Name') -Contains 'zzz-no-such-text').Rows | Should -Be 0
        (Get-Content -LiteralPath $path -Raw) | Should -Match '"Name"'
    }

    It 'writes a self-contained HTML page with the title, organization and escaped values' {
        $path = Join-Path $script:out 'plan.html'
        $evil = [pscustomobject]@{ Status = 'SKIP'; Name = '<script>alert(1)</script>'; Reason = 'a & b "quoted"' }
        Export-SmtpMigrationCustomReport -Rows (@($script:rows) + $evil) -Path $path -Format Html -Columns @('Status', 'Name', 'Reason') -Title 'Check <plan>' -Organization 'Example & Co' | Out-Null
        $html = Get-Content -LiteralPath $path -Raw
        $html | Should -Match 'Check &lt;plan&gt;'
        $html | Should -Match 'Example &amp; Co'
        $html | Should -Not -Match '<script'
        $html | Should -Match '&lt;script&gt;alert\(1\)&lt;/script&gt;'
        $html | Should -Not -Match 'https?://'
        $html | Should -Match 'SKIP: \d+'
    }

    It 'joins lists instead of printing System.Object[]' {
        $path = Join-Path $script:out 'list.csv'
        Export-SmtpMigrationCustomReport -Rows @([pscustomobject]@{ Name = 'x'; Addresses = @('a@example.com', 'b@example.com') }) -Path $path | Out-Null
        (Get-Content -LiteralPath $path -Raw) | Should -Match 'a@example\.com; b@example\.com'
    }
}

Describe 'Entra Connect server detection' {
    It 'reads the server name from the sync account description' -TestCases @(
        @{ Text = 'Account created by Microsoft Azure Active Directory Connect with installation identifier 0a1b2c running on computer SYNC01 configured to synchronize to tenant example.onmicrosoft.com. This account must have directory replication permissions.'; Expected = 'SYNC01' }
        @{ Text = 'Account created by the Windows Azure Active Directory Synchronization tool with installation identifier x running on computer aadc-02.demo.local.'; Expected = 'aadc-02.demo.local' }
        @{ Text = 'Some other service account'; Expected = '' }
        @{ Text = ''; Expected = '' }
    ) {
        Get-MigSyncServerFromDescription -Description $Text | Should -Be $Expected
    }

    It 'returns the demo server in demo mode and needs a connection otherwise' {
        Connect-SmtpMigrationDemo | Out-Null
        $found = @(Find-SmtpMigrationSyncServer)
        $found.Count | Should -Be 1
        $found[0].Server | Should -Be 'demo-sync01'
    }
}

Describe 'User notice' {
    It 'writes a filled-in notice for every account that will change' {
        $plan = Get-DemoPlan
        $ready = @($plan.Plan | Where-Object { $_.Status -eq 'READY' })
        $folder = Join-Path $TestDrive 'notice'
        $n = Export-SmtpMigrationUserNotice -Rows $plan.Plan -OutputFolder $folder -ChangeDate 'Monday 14 December' -Organization 'Example Org' -Contact 'the help desk at helpdesk@example.com'
        $n.Count | Should -Be $ready.Count
        $text = [IO.File]::ReadAllText($n.Filled)
        $text | Should -Not -Match '\{(Name|CurrentAddress|NewAddress|SignInChange)\}'
        foreach ($r in $ready) {
            $text.Contains("To: $($r.CurrentPrimarySMTP)") | Should -BeTrue
            $text.Contains("from $($r.CurrentPrimarySMTP) to $($r.ProposedPrimarySMTP) on Monday 14 December") | Should -BeTrue
            $text.Contains("Hello $($r.Name),") | Should -BeTrue
        }
        $text | Should -Match 'contact the help desk at helpdesk@example\.com'
        $text | Should -Match 'Example Org'
        [IO.File]::ReadAllText($n.Template) | Should -Match '\{NewAddress\}'
        @(Get-ChildItem -LiteralPath $n.Folder -Filter *.txt).Count | Should -Be $ready.Count
        $emls = @(Get-ChildItem -LiteralPath $n.Folder -Filter *.eml)
        $emls.Count | Should -Be $ready.Count
        $eml = [IO.File]::ReadAllText($emls[0].FullName)
        $eml | Should -Match '(?m)^X-Unsent: 1'
        $eml | Should -Match '(?m)^To: \S+@old\.example\.com'
        # Each .eml is a designed HTML notice with a plain-text version.
        $eml | Should -Match '(?m)^Content-Type: multipart/alternative; boundary="(=_SmtpMigrationNotice_[0-9a-f]+)"'
        $edge = [regex]::Match($eml, 'boundary="([^"]+)"').Groups[1].Value
        $parts = @($eml -split [regex]::Escape("--$edge") | Where-Object { $_ -match 'Content-Type: text/' })
        $parts.Count | Should -Be 2
        $parts[0] | Should -Match 'Content-Type: text/plain; charset=utf-8'
        $parts[1] | Should -Match 'Content-Type: text/html; charset=utf-8'
        $body = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String(((($parts[0] -split "`r`n`r`n", 2)[1]) -replace '\s', '')))
        $body | Should -Match 'Monday 14 December'
        $body | Should -Not -Match '\{'
        $html = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String(((($parts[1] -split "`r`n`r`n", 2)[1]) -replace '\s|-+$', '')))
        $html | Should -Match '^<!DOCTYPE html>'
        $html | Should -Match 'Monday 14 December'
        $html | Should -Match 'Example Org'
        $html | Should -Not -Match '\{\{|\{Name\}'
        @(Get-ChildItem -LiteralPath $n.Folder -Filter *.html).Count | Should -Be $ready.Count
    }

    It 'designs the notice as an HTML email and escapes every value' {
        $person = [pscustomobject]@{ Name = 'Pat <b>O''Neil</b> & Co'; CurrentAddress = 'pat@old.example.com'; NewAddress = 'pat@new.example.com'; SignInChange = 'Your sign-in name does not change. Sign in exactly as before.' }
        $n = Get-SmtpMigrationUserNoticeText -Person $person -ChangeDate 'Monday 14 December <script>' -Organization 'Example {{Help}} Org' -Contact 'the help desk at helpdesk@example.com'
        $n.Html | Should -Match 'Hello Pat &lt;b&gt;O''Neil&lt;/b&gt; &amp; Co,'
        $n.Html | Should -Not -Match '<script>|<b>O'
        $n.Html | Should -Match 'Monday 14 December &lt;script&gt;'
        $n.Html.Contains('Example {{Help}} Org') | Should -BeTrue
        $n.Html.Contains('pat@old.example.com') | Should -BeTrue
        $n.Html.Contains('pat@new.example.com') | Should -BeTrue
        $n.Html | Should -Match 'Contact the help desk at helpdesk@example\.com\.'
        $n.Html | Should -Not -Match '<(script|img|link|style)\b'
        $n.Body | Should -Match 'Hello Pat <b>O''Neil</b> & Co,'
        (Get-SmtpMigrationUserNoticeText).Html | Should -Match 'When:</span> Soon'
    }

    It 'words the date from a calendar date, a time and a note' {
        $d = [datetime]'2026-12-14T18:00:00'
        $day = $d.ToString('dddd d MMMM yyyy')
        Format-SmtpMigrationNoticeDate -Date $d | Should -Be $day
        Format-SmtpMigrationNoticeDate -Date $d -IncludeTime | Should -Be "$day at $($d.ToString('t'))"
        Format-SmtpMigrationNoticeDate -Date $d -IncludeTime -Note ' after hours ' | Should -Be "$day at $($d.ToString('t')), after hours"
        Format-SmtpMigrationNoticeDate -Note 'next week' | Should -Be 'next week'
        Format-SmtpMigrationNoticeDate | Should -Be ''
    }

    It 'says so in a real sentence when the sign-in name does not change' {
        $plan = Get-DemoPlan
        $list = @(Get-SmtpMigrationUserNoticeList -Rows $plan.Plan)
        foreach ($p in $list) { $p.SignInChange | Should -Match '^Your sign-in name ' }
        (Get-SmtpMigrationUserNoticeText).Body | Should -Match '\{SignInChange\}'
    }

    It 'keeps general wording when no date or contact is given' {
        $plan = Get-DemoPlan
        $n = Export-SmtpMigrationUserNotice -Rows $plan.Plan -OutputFolder (Join-Path $TestDrive 'notice2')
        $text = [IO.File]::ReadAllText($n.Filled)
        $text | Should -Match 'is changing soon'
        $text | Should -Match 'contact the IT help desk'
    }
}

Describe 'Outlook drafts' {
    It 'explains what to do when Outlook is not on this computer' {
        $outlookHere = $false
        try { $outlookHere = [bool][Type]::GetTypeFromProgID('Outlook.Application') } catch { }
        if ($outlookHere) { Set-ItResult -Skipped -Because 'Outlook is installed here, and this test must not create drafts'; return }
        $plan = Get-DemoPlan
        { New-SmtpMigrationOutlookDrafts -Rows $plan.Plan } | Should -Throw '*classic Outlook*'
    }

    It 'does nothing when nobody is marked to change' {
        @(New-SmtpMigrationOutlookDrafts -Rows @()).Count | Should -Be 0
    }
}

Describe 'Sending notices' {
    BeforeEach {
        $script:plan = Get-DemoPlan
        $script:ready = @($script:plan.Plan | Where-Object { $_.Status -eq 'READY' })
        $script:log = Join-Path $TestDrive ("send-{0}.csv" -f [Guid]::NewGuid().ToString('N'))
        Connect-SmtpMigrationMailSender | Out-Null
    }

    It 'refuses without the exact word SEND and sends nothing' {
        { Send-SmtpMigrationUserNotices -Rows $plan.Plan -Confirmation 'send' -LogPath $log } | Should -Throw '*not confirmed*'
        @(Get-SmtpMigrationFakeSentMail).Count | Should -Be 0
        Test-Path -LiteralPath $log | Should -BeFalse
    }

    It 'refuses when not signed in' {
        Disconnect-SmtpMigrationMailSender
        { Send-SmtpMigrationUserNotices -Rows $plan.Plan -Confirmation 'SEND' -LogPath $log } | Should -Throw '*Sign in*'
    }

    It 'sends one filled-in notice per person and logs each' {
        $r = @(Send-SmtpMigrationUserNotices -Rows $plan.Plan -Confirmation 'SEND' -LogPath $log -ChangeDate 'Monday 14 December')
        $r.Count | Should -Be $ready.Count
        @($r | Where-Object { $_.Result -ne 'DEMO' }).Count | Should -Be 0
        $sent = @(Get-SmtpMigrationFakeSentMail)
        $sent.Count | Should -Be $ready.Count
        foreach ($m in $sent) { $m.Body | Should -Not -Match '\{'; $m.Body | Should -Match 'Monday 14 December'; $m.Html | Should -Match '^<!DOCTYPE html>'; $m.Html | Should -Match 'Monday 14 December' }
        @($sent | ForEach-Object { $_.To } | Sort-Object -Unique).Count | Should -Be $ready.Count
        @(Get-SmtpMigrationNoticeSendLog -LogPath $log).Count | Should -Be $ready.Count
    }

    It 'never mails anyone twice: a second run skips everyone already sent' {
        Send-SmtpMigrationUserNotices -Rows $plan.Plan -Confirmation 'SEND' -LogPath $log | Out-Null
        $again = @(Send-SmtpMigrationUserNotices -Rows $plan.Plan -Confirmation 'SEND' -LogPath $log)
        @($again | Where-Object { $_.Result -ne 'ALREADY SENT' }).Count | Should -Be 0
        @(Get-SmtpMigrationFakeSentMail).Count | Should -Be $ready.Count
    }

    It 'stops when asked and continues where it left off' {
        $first = @(Send-SmtpMigrationUserNotices -Rows $plan.Plan -Confirmation 'SEND' -LogPath $log -MaxCount 2)
        @($first | Where-Object { $_.Result -eq 'DEMO' }).Count | Should -Be 2
        @($first | Where-Object { $_.Result -eq 'NOT SENT' }).Count | Should -Be ($ready.Count - 2)
        $rest = @(Send-SmtpMigrationUserNotices -Rows $plan.Plan -Confirmation 'SEND' -LogPath $log)
        @($rest | Where-Object { $_.Result -eq 'ALREADY SENT' }).Count | Should -Be 2
        @($rest | Where-Object { $_.Result -eq 'DEMO' }).Count | Should -Be ($ready.Count - 2)
        @(Get-SmtpMigrationFakeSentMail).Count | Should -Be $ready.Count
    }

    It 'sends to the new address or to both when asked' {
        $both = @(Send-SmtpMigrationUserNotices -Rows $plan.Plan -Confirmation 'SEND' -LogPath $log -SendTo Both)
        $both[0].To | Should -Match 'old\.example\.com; .+new\.example\.gov'
    }

    It 'sends a test only to the address given, marked as a test' {
        $t = Send-SmtpMigrationNoticeTest -Rows $plan.Plan -TestTo 'admin@example.com'
        $t.To | Should -Be 'admin@example.com'
        $sent = @(Get-SmtpMigrationFakeSentMail)
        $sent.Count | Should -Be 1
        $sent[0].To | Should -Be 'admin@example.com'
        $sent[0].Subject | Should -Match '^\[TEST\]'
        { Send-SmtpMigrationNoticeTest -Rows $plan.Plan -TestTo 'not an address' } | Should -Throw '*not an email address*'
    }
}

Describe 'Past runs' {
    It 'lists the runs under the reports folder, newest first, with what happened to each' {
        $root = Join-Path $TestDrive 'runs'
        $mk = {
            param($Name, $Json, $Age)
            $dir = Join-Path $root $Name
            New-Item -ItemType Directory -Path $dir -Force | Out-Null
            $file = Join-Path $dir 'PreChange-Backup.json'
            Set-Content -LiteralPath $file -Value $Json -Encoding UTF8
            (Get-Item -LiteralPath $file).LastWriteTime = (Get-Date).AddMinutes(-$Age)
            $dir
        }
        $checked = & $mk 'AD-1' '{ "Kind": "Addresses", "Settings": { "Mode": "Live", "Server": "dc01.example.com" }, "Objects": [ { "Directory": "AD", "Name": "A" }, { "Directory": "AD", "Name": "B" } ] }' 40
        $applied = & $mk 'AD-2' '{ "Kind": "Addresses", "Settings": { "Mode": "Demo", "Server": "demo-dc" }, "Objects": [ { "Directory": "AD", "Name": "A" }, { "Directory": "AD", "Name": "B" }, { "Directory": "AD", "Name": "C" } ] }' 30
        Set-Content -LiteralPath (Join-Path $applied 'PostChange-Results.csv') -Value "Name,Result`r`nA,SUCCESS`r`nB,SUCCESS`r`nC,FAILED"
        $undone = & $mk 'Cloud-3' '{ "Kind": "Addresses", "Settings": { "Mode": "Live", "Server": "example.onmicrosoft.com" }, "Objects": [ { "Directory": "EXO", "Name": "A" } ] }' 20
        Set-Content -LiteralPath (Join-Path $undone 'PostChange-Results.csv') -Value "Name,Result`r`nA,SUCCESS"
        Set-Content -LiteralPath (Join-Path $undone 'Rollback-Results-20261203-090000.csv') -Value "Name,Result`r`nA,RESTORED"
        [void](& $mk 'UpnSuffix-4' '{ "Kind": "UpnSuffix", "Settings": { "Server": "dc01.example.com", "Domain": "corp.example.com" }, "Objects": [ { "Directory": "AD", "Name": "new.example.com" } ] }' 10)
        [void](& $mk 'Broken-5' '{ not json' 5)
        New-Item -ItemType Directory -Path (Join-Path $root 'Report-6') -Force | Out-Null

        $runs = @(Get-SmtpMigrationRunHistory -Root $root)
        $runs.Count | Should -Be 5
        @($runs | ForEach-Object { $_.Folder }) | Should -Be @('Broken-5', 'UpnSuffix-4', 'Cloud-3', 'AD-2', 'AD-1')
        $runs[0].State | Should -Be 'Backup cannot be read'
        $runs[1].Type | Should -Be 'Sign-in suffix added'; $runs[1].State | Should -Be 'Applied'
        $runs[2].Where | Should -Be 'Exchange Online'; $runs[2].Undone | Should -BeTrue; $runs[2].State | Should -Match '^Undone '
        $runs[3].Where | Should -Be 'Demo'; $runs[3].Accounts | Should -Be 3; $runs[3].Changed | Should -Be '2'; $runs[3].State | Should -Be 'Applied'
        $runs[4].Where | Should -Be 'Active Directory'; $runs[4].State | Should -Be 'Checked only, nothing applied'; $runs[4].Changed | Should -Be ''
        $runs[3].BackupPath | Should -Be (Join-Path $applied 'PreChange-Backup.json')
    }

    It 'returns nothing for a missing folder' {
        @(Get-SmtpMigrationRunHistory -Root (Join-Path $TestDrive 'nope')).Count | Should -Be 0
        @(Get-SmtpMigrationRunHistory -Root '').Count | Should -Be 0
    }
}

Describe 'Sign-in safety (federated and unverified domains)' {
    BeforeAll {
        Connect-SmtpMigrationDemo | Out-Null
        function Get-Warn { param($Old, $New, $Dir = 'AD', [bool]$Upn = $true, $Detail = '') @(Get-SmtpMigrationSignInWarnings -OldDomain 'old.example.com' -NewDomain 'new.example.org' -Directory $Dir -ChangesUpn $Upn -OldType $Old -NewType $New -NewDetail $Detail) }
    }

    It 'says nothing when both domains are managed' {
        @(Get-Warn 'Managed' 'Managed').Count | Should -Be 0
        @(Get-Warn 'Managed' 'Managed' -Upn $false).Count | Should -Be 0
    }
    It 'warns when sign-in names move to a domain that is not verified in Microsoft 365' {
        $w = @(Get-Warn 'Managed' 'Unknown')
        $w[0].Level | Should -Be 'Warning'
        $w[0].Text | Should -Match 'onmicrosoft\.com'
        @(Get-Warn 'Managed' 'Unknown' -Dir 'EXO')[0].Text | Should -Match 'not a verified domain'
    }
    It 'warns when sign-in names move to a federated domain and names the sign-in service' {
        $w = @(Get-Warn 'Managed' 'Federated' -Detail 'sts.example.org')
        $w[0].Level | Should -Be 'Warning'
        $w[0].Text | Should -Match 'sts\.example\.org'
        $w[0].Text | Should -Match 'pilot'
        @(Get-Warn 'Federated' 'Federated').Count | Should -Be 2
        @(Get-Warn 'Managed' 'Federated' -Dir 'EXO')[0].Text | Should -Match 'Cloud-only'
    }
    It 'warns when people move from federated to cloud sign-in' {
        $w = @(Get-Warn 'Federated' 'Managed')
        $w[0].Level | Should -Be 'Warning'
        $w[0].Text | Should -Match 'password hash sync'
    }
    It 'only notes, and does not warn, when the domain could not be checked or only email changes' {
        @(Get-Warn 'Managed' 'NotChecked')[0].Level | Should -Be 'Note'
        $w = @(Get-Warn 'Federated' 'Federated' -Upn $false)
        $w.Count | Should -Be 1
        $w[0].Level | Should -Be 'Note'
    }
    It 'never goes online for the demo directory' {
        (Get-SmtpMigrationDomainSignIn -Domain 'new.example.org').Type | Should -Be 'Managed'
        (Get-SmtpMigrationDomainSignIn -Domain 'not a domain').Type | Should -Be 'NotChecked'
        Test-SmtpMigrationCloudSync | Should -BeFalse
    }
    It 'reads the answer of the sign-in service' {
        InModuleScope SmtpMigration {
            $f = ConvertTo-MigDomainSignIn -Domain 'example.org' -Data ([pscustomobject]@{ NameSpaceType = 'Federated'; AuthURL = 'https://sts.example.org/adfs/ls/?x=1' })
            $f.Type | Should -Be 'Federated'
            $f.Detail | Should -Be 'sts.example.org'
            (ConvertTo-MigDomainSignIn -Domain 'example.org' -Data ([pscustomobject]@{ NameSpaceType = 'Unknown' })).Type | Should -Be 'Unknown'
            (ConvertTo-MigDomainSignIn -Domain 'example.org' -Data ([pscustomobject]@{ NameSpaceType = 'Odd' })).Type | Should -Be 'NotChecked'
            (ConvertTo-MigDomainSignIn -Domain 'example.org' -Data $null).Type | Should -Be 'NotChecked'
        }
    }
}

Describe 'Deleting past runs' {
    BeforeEach {
        $script:runRoot = Join-Path $TestDrive ("del-" + [guid]::NewGuid().ToString('N'))
        foreach ($n in @('AD-1', 'AD-2', 'AD-3')) {
            New-Item -ItemType Directory -Path (Join-Path $script:runRoot $n) -Force | Out-Null
            Set-Content -LiteralPath (Join-Path $script:runRoot "$n\PreChange-Backup.json") -Value '{ "Kind": "Addresses", "Objects": [] }' -Encoding UTF8
            Set-Content -LiteralPath (Join-Path $script:runRoot "$n\Plan.csv") -Value 'Name'
        }
        New-Item -ItemType Directory -Path (Join-Path $script:runRoot 'Not-A-Run') -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $script:runRoot 'Not-A-Run\notes.txt') -Value 'keep me'
    }

    It 'deletes one run and leaves the others' {
        $r = @(Remove-SmtpMigrationRun -Root $script:runRoot -Folder 'AD-2' -Permanent)
        $r[0].Removed | Should -BeTrue
        Test-Path (Join-Path $script:runRoot 'AD-2') | Should -BeFalse
        @(Get-SmtpMigrationRunHistory -Root $script:runRoot).Count | Should -Be 2
    }
    It 'deletes several runs, or all of them' {
        $all = @(Get-SmtpMigrationRunHistory -Root $script:runRoot | ForEach-Object { $_.Folder })
        $r = @(Remove-SmtpMigrationRun -Root $script:runRoot -Folder $all -Permanent)
        @($r | Where-Object { $_.Removed }).Count | Should -Be 3
        @(Get-SmtpMigrationRunHistory -Root $script:runRoot).Count | Should -Be 0
        Test-Path (Join-Path $script:runRoot 'Not-A-Run\notes.txt') | Should -BeTrue
    }
    It 'sends the folder to the Recycle Bin by default' {
        $r = @(Remove-SmtpMigrationRun -Root $script:runRoot -Folder 'AD-1')
        $r[0].Error | Should -Be ''
        $r[0].Removed | Should -BeTrue
        Test-Path (Join-Path $script:runRoot 'AD-1') | Should -BeFalse
    }
    It 'refuses anything that is not a run folder directly under the reports folder' {
        $outside = Join-Path $TestDrive 'outside'
        New-Item -ItemType Directory -Path $outside -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $outside 'PreChange-Backup.json') -Value '{}'
        $r = @(Remove-SmtpMigrationRun -Root $script:runRoot -Folder @('Not-A-Run', '..\outside', '..', 'Missing', (Join-Path $outside '')) -Permanent)
        @($r | Where-Object { $_.Removed }).Count | Should -Be 0
        @($r | Where-Object { $_.Error }).Count | Should -Be 5
        Test-Path (Join-Path $script:runRoot 'Not-A-Run\notes.txt') | Should -BeTrue
        Test-Path (Join-Path $outside 'PreChange-Backup.json') | Should -BeTrue
        Test-Path $script:runRoot | Should -BeTrue
    }
}

Describe 'Time left while sending' {
    It 'says nothing until there is something to go on, and nothing when finished' {
        Format-SmtpMigrationTimeLeft -Done 0 -Total 100 -ElapsedSeconds 0 | Should -Be ''
        Format-SmtpMigrationTimeLeft -Done 100 -Total 100 -ElapsedSeconds 210 | Should -Be ''
        Format-SmtpMigrationTimeLeft -Done 5 -Total 0 -ElapsedSeconds 10 | Should -Be ''
    }
    It 'gives minutes, then hours, from the pace so far' {
        Format-SmtpMigrationTimeLeft -Done 95 -Total 100 -ElapsedSeconds 200 | Should -Be 'less than a minute left'
        Format-SmtpMigrationTimeLeft -Done 50 -Total 100 -ElapsedSeconds 60 | Should -Be 'about 1 minute left'
        Format-SmtpMigrationTimeLeft -Done 30 -Total 330 -ElapsedSeconds 63 | Should -Be 'about 11 minutes left'
        Format-SmtpMigrationTimeLeft -Done 100 -Total 4000 -ElapsedSeconds 210 | Should -Be 'about 2 hours 17 min left'
        Format-SmtpMigrationTimeLeft -Done 100 -Total 1800 -ElapsedSeconds 210 | Should -Be 'about 1 hour left'
    }
}

Describe 'Report headings in plain words' {
    It 'names the known columns and splits the others into words' {
        Get-SmtpMigrationReportColumnLabel -Columns 'CurrentPrimarySMTP', 'ProposedUPN', 'Status', 'ThisRunStatus', 'OldUPNSuffix' | Should -Be @('Current address', 'New sign-in name', 'Status', 'This run status', 'Old UPN suffix')
    }

    It 'never gives two columns the same heading' {
        $t = Get-SmtpMigrationReportColumnLabel -Columns 'CurrentPrimarySMTP', 'CurrentAddress' -AsTable
        $t.CurrentPrimarySMTP | Should -Be 'Current address'
        $t.CurrentAddress | Should -Be 'Current address (CurrentAddress)'
    }

    It 'uses the headings in the saved page and spreadsheet, and the field names without them' {
        $rows = @([pscustomobject]@{ Name = 'Jane <Doe>'; CurrentPrimarySMTP = 'jane@old.example.com'; Status = 'READY' })
        $labels = Get-SmtpMigrationReportColumnLabel -Columns 'Name', 'CurrentPrimarySMTP', 'Status' -AsTable
        $html = Join-Path $TestDrive 'labels.html'
        Export-SmtpMigrationCustomReport -Rows $rows -Path $html -Format Html -Labels $labels | Out-Null
        $page = [IO.File]::ReadAllText($html)
        $page | Should -Match '<th>Current address</th>'
        $page | Should -Not -Match 'CurrentPrimarySMTP'
        $page | Should -Match 'Jane &lt;Doe&gt;'
        $csv = Join-Path $TestDrive 'labels.csv'
        Export-SmtpMigrationCustomReport -Rows $rows -Path $csv -Format Csv -Labels $labels | Out-Null
        (Import-Csv -LiteralPath $csv)[0].'Current address' | Should -Be 'jane@old.example.com'
        $plain = Join-Path $TestDrive 'plain.csv'
        Export-SmtpMigrationCustomReport -Rows $rows -Path $plain -Format Csv | Out-Null
        (Import-Csv -LiteralPath $plain)[0].CurrentPrimarySMTP | Should -Be 'jane@old.example.com'
    }
}
