#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
    Update logic: versions, trusted URLs, release parsing, safe release notes,
    check scheduling and download verification. No network is used.

        Invoke-Pester -Path .\tests -Output Detailed
#>

BeforeAll {
    $app = Join-Path (Split-Path -Parent $PSScriptRoot) 'src\app'
    . (Join-Path $app 'AppUpdates.ps1')

    function New-Release {
        param([string]$Tag = 'v1.2.0', [string]$Digest = ('sha256:' + ('ab' * 32)), [string]$Url, [long]$Size = 5000000, [switch]$Draft, [switch]$Prerelease, [switch]$NoExe, [switch]$WithSha)
        if (-not $Url) { $Url = "https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/download/$Tag/SmtpMigrationUtility.exe" }
        $assets = @()
        if (-not $NoExe) { $assets += [pscustomobject]@{ name = 'SmtpMigrationUtility.exe'; browser_download_url = $Url; size = $Size; digest = $Digest } }
        if ($WithSha) { $assets += [pscustomobject]@{ name = 'SmtpMigrationUtility.exe.sha256'; browser_download_url = "https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/download/$Tag/SmtpMigrationUtility.exe.sha256"; size = 90 } }
        [pscustomobject]@{ tag_name = $Tag; draft = [bool]$Draft; prerelease = [bool]$Prerelease; body = "- One`n- Two"; html_url = "https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/$Tag"; published_at = '2026-12-01T00:00:00Z'; assets = $assets }
    }

    # The address check each background job carries (they run in their own
    # runspace, so they cannot call Test-AppTrustedUrl): the scriptblock assigned
    # to $allowed inside the job.
    function Get-JobAllowlist {
        param([scriptblock]$Job)
        $assign = $Job.Ast.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$allowed' }, $true)
        return (& ([scriptblock]::Create($assign.Right.Extent.Text)))
    }
}

Describe 'Versions' {
    It 'compares X.Y.Z numerically' {
        Compare-AppVersion '1.10.0' '1.9.9' | Should -Be 1
        Compare-AppVersion '1.0.0' '1.0.1' | Should -Be -1
        Compare-AppVersion 'v2.0.0' '2.0.0' | Should -Be 0
    }
    It 'accepts only plain X.Y.Z' {
        Test-AppVersionText '1.2.3' | Should -BeTrue
        Test-AppVersionText '1.2' | Should -BeFalse
        Test-AppVersionText '1.2.3-beta' | Should -BeFalse
        Test-AppVersionText '01.2.3' | Should -BeFalse
    }
}

Describe 'Trusted URLs' {
    It 'allows this repository over HTTPS only' {
        Test-AppTrustedUrl -Url 'https://api.github.com/repos/TechSavage1989/SMTP-Migration-Utility/releases/latest' -Kind Api | Should -BeTrue
        Test-AppTrustedUrl -Url 'https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/download/v1.0.0/SmtpMigrationUtility.exe' -Kind Download | Should -BeTrue
        Test-AppTrustedUrl -Url 'https://release-assets.githubusercontent.com/abc' -Kind Redirect | Should -BeTrue
    }
    It 'refuses other repositories, hosts, ports, plain HTTP and credentials (negative controls)' {
        Test-AppTrustedUrl -Url 'http://github.com/TechSavage1989/SMTP-Migration-Utility/releases/download/v1/x' -Kind Download | Should -BeFalse
        Test-AppTrustedUrl -Url 'https://github.com/someone/SMTP-Migration-Utility/releases/download/v1/x' -Kind Download | Should -BeFalse
        Test-AppTrustedUrl -Url 'https://github.com.evil.example/TechSavage1989/SMTP-Migration-Utility/releases/download/v1/x' -Kind Download | Should -BeFalse
        Test-AppTrustedUrl -Url 'https://github.com:8443/TechSavage1989/SMTP-Migration-Utility/releases/download/v1/x' -Kind Download | Should -BeFalse
        Test-AppTrustedUrl -Url 'https://user:pw@github.com/TechSavage1989/SMTP-Migration-Utility/releases/download/v1/x' -Kind Download | Should -BeFalse
        Test-AppTrustedUrl -Url 'https://objects.githubusercontent.com/x' -Kind Download | Should -BeFalse
        Test-AppTrustedUrl -Url 'not a url' -Kind Api | Should -BeFalse
    }
    It 'trusts the repository after its move to TechSavageWorks, and the API redirect to /repositories/{id}' {
        Test-AppTrustedUrl -Url 'https://api.github.com/repos/TechSavageWorks/SMTP-Migration-Utility/releases/latest' -Kind Api | Should -BeTrue
        Test-AppTrustedUrl -Url 'https://api.github.com/repositories/1481982125/releases/latest' -Kind Api | Should -BeTrue
        Test-AppTrustedUrl -Url 'https://github.com/TechSavageWorks/SMTP-Migration-Utility/releases/download/v1.2.1/SmtpMigrationUtility.exe' -Kind Download | Should -BeTrue
        Test-AppTrustedUrl -Url 'https://github.com/techsavageworks/smtp-migration-utility/releases/download/v1.2.1/SmtpMigrationUtility.exe' -Kind Redirect | Should -BeTrue
    }
    It 'still refuses any other owner and other /repositories paths (negative controls)' {
        Test-AppTrustedUrl -Url 'https://api.github.com/repos/evil/SMTP-Migration-Utility/releases/latest' -Kind Api | Should -BeFalse
        Test-AppTrustedUrl -Url 'https://api.github.com/repos/TechSavageWorksEvil/SMTP-Migration-Utility/releases/latest' -Kind Api | Should -BeFalse
        Test-AppTrustedUrl -Url 'https://api.github.com/repositories/abc/releases/latest' -Kind Api | Should -BeFalse
        Test-AppTrustedUrl -Url 'https://api.github.com/repositories/123/contents/x' -Kind Api | Should -BeFalse
        Test-AppTrustedUrl -Url 'http://api.github.com/repositories/123/releases/latest' -Kind Api | Should -BeFalse
        Test-AppTrustedUrl -Url 'https://github.com/repositories/123/releases/latest' -Kind Api | Should -BeFalse
        Test-AppTrustedUrl -Url 'https://github.com/evil/SMTP-Migration-Utility/releases/download/v1/x' -Kind Download | Should -BeFalse
        Test-AppTrustedUrl -Url 'https://github.com/evil/SMTP-Migration-Utility/releases/download/v1/x' -Kind Redirect | Should -BeFalse
    }
    It 'the update check job follows only this repository''s API addresses, either owner' {
        $ok = Get-JobAllowlist $script:AppCheckJob
        & $ok ([Uri]'https://api.github.com/repos/TechSavage1989/SMTP-Migration-Utility/releases/latest') | Should -BeTrue
        & $ok ([Uri]'https://api.github.com/repos/TechSavageWorks/SMTP-Migration-Utility/releases/latest') | Should -BeTrue
        & $ok ([Uri]'https://api.github.com/repositories/1481982125/releases/latest') | Should -BeTrue
        & $ok ([Uri]'https://api.github.com/repos/evil/SMTP-Migration-Utility/releases/latest') | Should -BeFalse
        & $ok ([Uri]'https://api.github.com/repositories/1481982125/contents/x') | Should -BeFalse
        & $ok ([Uri]'http://api.github.com/repositories/1481982125/releases/latest') | Should -BeFalse
        & $ok ([Uri]'https://api.github.com.evil.example/repositories/1/releases/latest') | Should -BeFalse
        & $ok ([Uri]'https://user:pw@api.github.com/repositories/1/releases/latest') | Should -BeFalse
        # Refused before anything is sent, so this needs no network.
        $r = & $script:AppCheckJob 'https://api.github.com/repos/evil/SMTP-Migration-Utility/releases/latest' '' 'test'
        $r.Status | Should -Be 0
        $r.Error | Should -Match 'Refused'
    }
    It 'the download job follows only this repository''s release files, either owner' {
        $ok = Get-JobAllowlist $script:AppDownloadJob
        & $ok ([Uri]'https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/download/v1.2.1/SmtpMigrationUtility.exe') | Should -BeTrue
        & $ok ([Uri]'https://github.com/TechSavageWorks/SMTP-Migration-Utility/releases/download/v1.2.1/SmtpMigrationUtility.exe') | Should -BeTrue
        & $ok ([Uri]'https://release-assets.githubusercontent.com/abc') | Should -BeTrue
        & $ok ([Uri]'https://github.com/evil/SMTP-Migration-Utility/releases/download/v1.2.1/SmtpMigrationUtility.exe') | Should -BeFalse
        & $ok ([Uri]'https://github.com/TechSavageWorks/SMTP-Migration-Utility/archive/main.zip') | Should -BeFalse
        & $ok ([Uri]'http://github.com/TechSavageWorks/SMTP-Migration-Utility/releases/download/v1.2.1/SmtpMigrationUtility.exe') | Should -BeFalse
    }
}

Describe 'Release parsing' {
    It 'reads a normal release' {
        $r = ConvertFrom-AppRelease (New-Release)
        $r.Usable | Should -BeTrue
        $r.Version | Should -Be '1.2.0'
        $r.Sha256 | Should -Be ('ab' * 32)
        $r.AssetSize | Should -Be 5000000
    }
    It 'accepts a checksum file when GitHub gives no digest' {
        $r = ConvertFrom-AppRelease (New-Release -Digest '' -WithSha)
        $r.Usable | Should -BeTrue
        $r.ShaAssetUrl | Should -Match 'SmtpMigrationUtility.exe.sha256$'
    }
    It 'reads a release that names the TechSavageWorks organization (after the move)' {
        $rel = New-Release -Url 'https://github.com/TechSavageWorks/SMTP-Migration-Utility/releases/download/v1.2.0/SmtpMigrationUtility.exe'
        $rel.html_url = 'https://github.com/TechSavageWorks/SMTP-Migration-Utility/releases/tag/v1.2.0'
        $r = ConvertFrom-AppRelease $rel
        $r.Usable | Should -BeTrue
        $r.AssetUrl | Should -Match '^https://github.com/TechSavageWorks/'
        $r.HtmlUrl | Should -Be 'https://github.com/TechSavageWorks/SMTP-Migration-Utility/releases/tag/v1.2.0'
    }
    It 'refuses another owner''s download and ignores its release page' {
        (ConvertFrom-AppRelease (New-Release -Url 'https://github.com/evil/SMTP-Migration-Utility/releases/download/v1.2.0/SmtpMigrationUtility.exe')).Usable | Should -BeFalse
        $rel = New-Release
        $rel.html_url = 'https://github.com/evil/SMTP-Migration-Utility/releases/tag/v1.2.0'
        (ConvertFrom-AppRelease $rel).HtmlUrl | Should -Be 'https://github.com/TechSavage1989/SMTP-Migration-Utility/releases'
    }
    It 'refuses drafts, previews, odd tags, missing files, foreign URLs and unverifiable releases' {
        (ConvertFrom-AppRelease (New-Release -Draft)).Usable | Should -BeFalse
        (ConvertFrom-AppRelease (New-Release -Prerelease)).Usable | Should -BeFalse
        (ConvertFrom-AppRelease (New-Release -Tag 'latest')).Usable | Should -BeFalse
        (ConvertFrom-AppRelease (New-Release -NoExe)).Usable | Should -BeFalse
        (ConvertFrom-AppRelease (New-Release -Url 'https://example.com/SmtpMigrationUtility.exe')).Usable | Should -BeFalse
        (ConvertFrom-AppRelease (New-Release -Digest '')).Usable | Should -BeFalse
        (ConvertFrom-AppRelease (New-Release -Size 0)).Usable | Should -BeFalse
    }
    It 'reads checksum files' {
        ConvertFrom-AppShaFile (('AB' * 32) + '  SmtpMigrationUtility.exe') | Should -Be ('ab' * 32)
        ConvertFrom-AppShaFile ('ab' * 32) | Should -Be ('ab' * 32)
        ConvertFrom-AppShaFile (('ab' * 32) + '  other.exe') | Should -Be ''
        ConvertFrom-AppShaFile 'nonsense' | Should -Be ''
    }
}

Describe 'Release notes' {
    It 'keeps markup as plain text' {
        $blocks = @(ConvertFrom-AppReleaseNotes "- <img src=x onerror=alert(1)> and <script>x</script>")
        $blocks.Count | Should -Be 1
        (@($blocks[0].Segments) | ForEach-Object { $_.Text }) -join '' | Should -Be '<img src=x onerror=alert(1)> and <script>x</script>'
    }
    It 'understands bullets, bold, code, links and headings' {
        $blocks = @(ConvertFrom-AppReleaseNotes "## New things`n- **Bold** and ``code`` and [a link](https://example.com)")
        $blocks[0].Kind | Should -Be 'Heading'
        $blocks[0].Segments[0].Text | Should -Be 'NEW THINGS'
        $segs = @($blocks[1].Segments)
        ($segs | Where-Object Bold).Text | Should -Be 'Bold'
        ($segs | Where-Object Code).Text | Should -Be 'code'
        ($segs | ForEach-Object { $_.Text }) -join '' | Should -Be 'Bold and code and a link'
    }
    It 'shows up to four highlights and says when there is more' {
        $h = Get-AppReleaseHighlights "- a`n- b`n- c`n- d`n- e"
        @($h.Items).Count | Should -Be 4
        $h.HasMore | Should -BeTrue
        (Get-AppReleaseHighlights "- a`n- b").HasMore | Should -BeFalse
    }
}

Describe 'When to check' {
    BeforeEach {
        $s = Get-AppDefaultSettings
        $now = [datetime]'2026-12-03T12:00:00Z'
        $now = $now.ToUniversalTime()
    }
    It 'checks at startup, then every five minutes, and on focus after two' {
        Test-AppShouldCheck -Settings $s -Reason Startup -NowUtc $now | Should -BeTrue
        $s.LastCheckUtc = $now.AddMinutes(-3).ToString('o')
        Test-AppShouldCheck -Settings $s -Reason Timer -NowUtc $now | Should -BeFalse
        Test-AppShouldCheck -Settings $s -Reason Focus -NowUtc $now | Should -BeTrue
        $s.LastCheckUtc = $now.AddMinutes(-1).ToString('o')
        Test-AppShouldCheck -Settings $s -Reason Focus -NowUtc $now | Should -BeFalse
        $s.LastCheckUtc = $now.AddMinutes(-6).ToString('o')
        Test-AppShouldCheck -Settings $s -Reason Timer -NowUtc $now | Should -BeTrue
    }
    It 'never runs two checks at once, offline, or during a back-off' {
        Test-AppShouldCheck -Settings $s -Reason Manual -NowUtc $now -InFlight $true | Should -BeFalse
        Test-AppShouldCheck -Settings $s -Reason Startup -NowUtc $now -Online $false | Should -BeFalse
        $s.BackoffUntilUtc = $now.AddMinutes(10).ToString('o')
        Test-AppShouldCheck -Settings $s -Reason Timer -NowUtc $now | Should -BeFalse
    }
    It 'respects the automatic-check setting but still allows a manual check with a cool-down' {
        $s.AutoCheck = $false
        Test-AppShouldCheck -Settings $s -Reason Startup -NowUtc $now | Should -BeFalse
        Test-AppShouldCheck -Settings $s -Reason Manual -NowUtc $now | Should -BeTrue
        $s.LastCheckUtc = $now.AddSeconds(-10).ToString('o')
        Test-AppShouldCheck -Settings $s -Reason Manual -NowUtc $now | Should -BeFalse
    }
    It 'backs off using Retry-After, then the rate-limit reset, then 15 minutes' {
        (Get-AppBackoffUntil -NowUtc $now -RetryAfter '120') | Should -Be $now.AddSeconds(120)
        $reset = [long]($now.AddHours(1) - (New-Object DateTime 1970, 1, 1, 0, 0, 0, ([DateTimeKind]::Utc))).TotalSeconds
        (Get-AppBackoffUntil -NowUtc $now -RateLimitReset ([string]$reset)) | Should -Be $now.AddHours(1)
        (Get-AppBackoffUntil -NowUtc $now) | Should -Be $now.AddMinutes(15)
    }
}

Describe 'Window position' {
    BeforeAll {
        $script:one = @(@{ Left = 0; Top = 0; Width = 1920; Height = 1040 })
        $script:two = @(@{ Left = 0; Top = 0; Width = 1920; Height = 1040 }, @{ Left = 1920; Top = 0; Width = 2560; Height = 1400 })
    }

    It 'opens where it was, on the same monitor' {
        $p = Get-AppWindowPlacement -Saved @{ Left = '2100'; Top = '120'; Width = '1400'; Height = '900'; State = 'Normal' } -Screens $two
        $p.Left | Should -Be 2100; $p.Top | Should -Be 120; $p.Width | Should -Be 1400; $p.Height | Should -Be 900
        $p.Maximized | Should -BeFalse; $p.Moved | Should -BeFalse
    }

    It 'remembers maximized' {
        (Get-AppWindowPlacement -Saved @{ Left = '2100'; Top = '120'; Width = '1400'; Height = '900'; State = 'Maximized' } -Screens $two).Maximized | Should -BeTrue
    }

    It 'comes back on screen when its monitor is gone' {
        $p = Get-AppWindowPlacement -Saved @{ Left = '2100'; Top = '120'; Width = '1400'; Height = '900'; State = 'Normal' } -Screens $one
        $p.Moved | Should -BeTrue
        $p.Left | Should -BeGreaterOrEqual 0; ($p.Left + $p.Width) | Should -BeLessOrEqual 1920
        $p.Top | Should -BeGreaterOrEqual 0; ($p.Top + $p.Height) | Should -BeLessOrEqual 1040
    }

    It 'shrinks to fit a smaller screen and never goes below the minimum that fits' {
        $p = Get-AppWindowPlacement -Saved @{ Left = '100'; Top = '100'; Width = '3000'; Height = '2000'; State = 'Normal' } -Screens $one
        $p.Width | Should -Be 1920; $p.Height | Should -Be 1040; $p.Left | Should -Be 0; $p.Top | Should -Be 0
        (Get-AppWindowPlacement -Saved @{ Left = '100'; Top = '100'; Width = '200'; Height = '150'; State = 'Normal' } -Screens $one).Width | Should -Be 760
    }

    It 'uses the default when nothing usable was saved' {
        Get-AppWindowPlacement -Saved @{} -Screens $one | Should -BeNullOrEmpty
        Get-AppWindowPlacement -Saved @{ Left = 'x'; Top = '1'; Width = '900'; Height = '700' } -Screens $one | Should -BeNullOrEmpty
        Get-AppWindowPlacement -Saved @{ Left = '1'; Top = '1'; Width = 'NaN'; Height = '700' } -Screens $one | Should -BeNullOrEmpty
        Get-AppWindowPlacement -Saved @{ Left = '1'; Top = '1'; Width = '900'; Height = '700' } -Screens @() | Should -BeNullOrEmpty
    }
}

Describe 'Settings' {
    It 'keeps the window position and settings written by a newer version' {
        $dir = Join-Path $TestDrive 'merge'
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
        [IO.File]::WriteAllText((Join-Path $dir 'settings.json'), '{ "Theme": "Dark", "FutureSetting": "keep me", "FutureGroup": { "A": "1" } }')
        $s = Get-AppSettings -DataRoot $dir
        $s.Theme | Should -Be 'Dark'
        $s.Window = @{ Left = '10'; Top = '20'; Width = '1000'; Height = '700'; State = 'Maximized' }
        $s.Theme = 'Light'
        Save-AppSettings -DataRoot $dir -Settings $s
        $json = [IO.File]::ReadAllText((Join-Path $dir 'settings.json')) | ConvertFrom-Json
        $json.FutureSetting | Should -Be 'keep me'
        $json.FutureGroup.A | Should -Be '1'
        $json.Theme | Should -Be 'Light'
        $back = Get-AppSettings -DataRoot $dir
        $back.Window.State | Should -Be 'Maximized'
        $back.Window.Width | Should -Be '1000'
        $back.SettingsVersion | Should -Be '2'
    }

    It 'round-trips and survives a damaged file' {
        $dir = Join-Path $TestDrive 'data'
        $s = Get-AppDefaultSettings
        $s.Theme = 'Dark'; $s.AutoCheck = $false; $s.Form = @{ OldDomainBox = 'old.example.com' }
        Save-AppSettings -DataRoot $dir -Settings $s
        $back = Get-AppSettings -DataRoot $dir
        $back.Theme | Should -Be 'Dark'
        $back.AutoCheck | Should -BeFalse
        $back.Form.OldDomainBox | Should -Be 'old.example.com'
        Set-Content -LiteralPath (Join-Path $dir 'settings.json') -Value '{ not json'
        (Get-AppSettings -DataRoot $dir).Theme | Should -Be 'System'
    }

    It 'keeps every remembered entry and choice, a list of names with line breaks included' {
        $dir = Join-Path $TestDrive 'data-form'
        $s = Get-AppDefaultSettings
        $s.Form = @{ IdentityListBox = "one@example.com`r`ntwo@example.com"; UseListRadio = 'True'; UpdateUpnBox = 'False'; UpnModeBox = 'SmtpPrefix'; BatchSizeBox = '25'; NoticeOldMode = 'For'; NoticeOldUntil = '' }
        $s.NoticeContact = 'the help desk'; $s.Layout = @{ SideWidth = '250' }; $s.RunDeleteConfirm = 'Multiple'
        Save-AppSettings -DataRoot $dir -Settings $s
        $back = Get-AppSettings -DataRoot $dir
        foreach ($k in @($s.Form.Keys)) { $back.Form[$k] | Should -Be $s.Form[$k] }
        $back.NoticeContact | Should -Be 'the help desk'
        $back.Layout.SideWidth | Should -Be '250'
        $back.RunDeleteConfirm | Should -Be 'Multiple'
    }
}

Describe 'Download verification' {
    It 'rejects a file whose hash does not match (negative control) and a non-executable' {
        $f = Join-Path $TestDrive 'SmtpMigrationUtility-1.2.0.exe'
        [IO.File]::WriteAllBytes($f, [byte[]](1..200))
        $real = Get-AppFileSha256 $f
        Test-AppStagedUpdate -Path $f -ExpectedSha256 ('00' * 32) -Version '1.2.0' | Should -Match 'SHA-256'
        Test-AppStagedUpdate -Path $f -ExpectedSha256 $real -Version '1.2.0' | Should -Match '64-bit Windows program'
        Test-AppStagedUpdate -Path $f -Version '1.2.0' | Should -Match 'no SHA-256'
        Test-AppStagedUpdate -Path $f -ExpectedSha256 $real -ShaFileText (('cd' * 32) + '  SmtpMigrationUtility.exe') -Version '1.2.0' | Should -Match 'disagree'
    }
    It 'rejects a real Windows program that is not this app' {
        $notepad = Join-Path $env:SystemRoot 'System32\notepad.exe'
        $sha = Get-AppFileSha256 $notepad
        Test-AppStagedUpdate -Path $notepad -ExpectedSha256 $sha -Version '1.2.0' | Should -Match 'not SMTP Migration Utility'
    }
}

Describe 'Section sizes' {
    It 'remembers the sizes of resizable sections and keeps them when other settings are saved' {
        $dir = Join-Path $TestDrive 'layout'
        $s = Get-AppSettings -DataRoot $dir
        $s.Layout.Count | Should -Be 0
        $s.Layout['SetupHeight'] = '260'
        $s.Layout['LogHeight'] = '220'
        Save-AppSettings -DataRoot $dir -Settings $s
        $again = Get-AppSettings -DataRoot $dir
        $again.Layout['SetupHeight'] | Should -Be '260'
        $again.Layout['LogHeight'] | Should -Be '220'
        $again.Theme = 'Dark'
        Save-AppSettings -DataRoot $dir -Settings $again
        (Get-AppSettings -DataRoot $dir).Layout['SetupHeight'] | Should -Be '260'
    }
}

Describe 'Confirmation before deleting past runs' {
    It 'asks by default, remembers the choice and ignores a value it does not know' {
        $dir = Join-Path $TestDrive 'rundelete'
        (Get-AppSettings -DataRoot $dir).RunDeleteConfirm | Should -Be 'Always'
        (Get-AppSettings -DataRoot $dir).BannerColor | Should -Be 'Green'
        $c = Get-AppSettings -DataRoot $dir; $c.BannerColor = '#7a3fd1'
        Save-AppSettings -DataRoot $dir -Settings $c
        (Get-AppSettings -DataRoot $dir).BannerColor | Should -Be '#7a3fd1'
        $c.BannerColor = 'javascript:x'
        Save-AppSettings -DataRoot $dir -Settings $c
        (Get-AppSettings -DataRoot $dir).BannerColor | Should -Be 'Green'
        $s = Get-AppSettings -DataRoot $dir; $s.RunDeleteConfirm = 'Multiple'
        Save-AppSettings -DataRoot $dir -Settings $s
        (Get-AppSettings -DataRoot $dir).RunDeleteConfirm | Should -Be 'Multiple'
        $s.RunDeleteConfirm = 'Whatever'
        Save-AppSettings -DataRoot $dir -Settings $s
        (Get-AppSettings -DataRoot $dir).RunDeleteConfirm | Should -Be 'Always'
    }
}

Describe 'Addresses chosen in How to fix' {
    It 'start empty and survive saving and reading the settings back' {
        $dir = Join-Path $TestDrive 'choices'
        (Get-AppSettings -DataRoot $dir).AddressChoices | Should -Be ''
        $text = '[{"Id":"bwalker","Address":"ben.walker2@new.example.org","OldDomain":"old.example.com","NewDomain":"new.example.org","Directory":"AD","Chosen":"2026-12-05"}]'
        $c = Get-AppSettings -DataRoot $dir; $c.AddressChoices = $text
        Save-AppSettings -DataRoot $dir -Settings $c
        (Get-AppSettings -DataRoot $dir).AddressChoices | Should -Be $text
        $c.Theme = 'Dark'
        Save-AppSettings -DataRoot $dir -Settings (Get-AppSettings -DataRoot $dir)
        (Get-AppSettings -DataRoot $dir).AddressChoices | Should -Be $text
    }
}
