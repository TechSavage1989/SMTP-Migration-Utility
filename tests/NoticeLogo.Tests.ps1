#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
    The logo of the user notice: made small enough for email, carried inside the message
    (never a link to the internet), and gone again when it is removed.
#>

BeforeAll {
    $root = Join-Path (Split-Path -Parent $PSScriptRoot) 'src\app'
    Get-Module SmtpMigration | Remove-Module -Force
    Import-Module (Join-Path $root 'SmtpMigration\SmtpMigration.psd1') -Force
    . (Join-Path $root 'Samples\DemoDirectory.ps1')
    Add-Type -AssemblyName System.Drawing

    function New-TestPicture {
        param([string]$Path, [int]$Width, [int]$Height, [string]$Format = 'Jpeg')
        $bmp = New-Object System.Drawing.Bitmap $Width, $Height
        $g = [System.Drawing.Graphics]::FromImage($bmp)
        $g.Clear([System.Drawing.Color]::SteelBlue)
        $g.Dispose()
        $bmp.Save($Path, [System.Drawing.Imaging.ImageFormat]::$Format)
        $bmp.Dispose()
        $Path
    }
    $script:person = [pscustomobject]@{ Name = 'Jane Doe'; CurrentAddress = 'jane@old.example.com'; NewAddress = 'jane@new.example.org'; SignInChange = 'Your sign-in name does not change.' }
}

AfterAll { Set-SmtpMigrationNoticeLogo }

Describe 'Notice logo' {
    BeforeEach {
        Set-SmtpMigrationNoticeLogo
        $script:dir = Join-Path $TestDrive ("logo-" + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $script:dir -Force | Out-Null
        $script:png = Join-Path $script:dir 'kept\notice-logo.png'
    }

    It 'has no picture in the notice when no logo is set' {
        Get-SmtpMigrationNoticeLogo | Should -BeNullOrEmpty
        $n = Get-SmtpMigrationUserNoticeText -Person $script:person -Organization 'Example Org'
        $n.Html | Should -Not -Match '<img'
        $n.Logo | Should -BeNullOrEmpty
    }
    It 'turns a large JPG into a small PNG and shows it at up to 240 x 80' {
        $source = New-TestPicture (Join-Path $script:dir 'big.jpg') 960 200
        ConvertTo-SmtpMigrationNoticeLogo -Path $source -OutFile $script:png | Should -Be $script:png
        Set-SmtpMigrationNoticeLogo -Path $script:png
        $logo = Get-SmtpMigrationNoticeLogo
        $logo.Width | Should -Be 240
        $logo.Height | Should -Be 50
        $image = [System.Drawing.Image]::FromFile($script:png)
        try { $image.Width | Should -Be 480; $image.Height | Should -Be 100 } finally { $image.Dispose() }
    }
    It 'leaves a small picture at its own size' {
        $source = New-TestPicture (Join-Path $script:dir 'small.png') 120 40 'Png'
        [void](ConvertTo-SmtpMigrationNoticeLogo -Path $source -OutFile $script:png)
        Set-SmtpMigrationNoticeLogo -Path $script:png
        (Get-SmtpMigrationNoticeLogo).Width | Should -Be 120
        (Get-SmtpMigrationNoticeLogo).Height | Should -Be 40
    }
    It 'puts the logo inside the message, never as a link' {
        [void](ConvertTo-SmtpMigrationNoticeLogo -Path (New-TestPicture (Join-Path $script:dir 'a.jpg') 300 100) -OutFile $script:png)
        Set-SmtpMigrationNoticeLogo -Path $script:png
        $n = Get-SmtpMigrationUserNoticeText -Person $script:person -Organization 'Example <Org>'
        $n.Html | Should -Match '<img src="cid:notice-logo" width="240" height="80" alt="Example &lt;Org&gt;"'
        $n.Html | Should -Not -Match '<img[^>]+src="https?:'
        $n.Logo.ContentId | Should -Be 'notice-logo'
        $n.Logo.DataUri | Should -Match '^data:image/png;base64,'
    }
    It 'refuses a file that is not a picture, and SVG with a reason' {
        $text = Join-Path $script:dir 'notes.png'
        Set-Content -LiteralPath $text -Value 'this is not a picture, just some words that are long enough'
        { Set-SmtpMigrationNoticeLogo -Path $text } | Should -Throw '*must be a PNG*'
        { ConvertTo-SmtpMigrationNoticeLogo -Path $text -OutFile $script:png } | Should -Throw '*could not be read as a picture*'
        { ConvertTo-SmtpMigrationNoticeLogo -Path (Join-Path $script:dir 'logo.svg') -OutFile $script:png } | Should -Throw '*SVG*'
        Get-SmtpMigrationNoticeLogo | Should -BeNullOrEmpty
    }
    It 'saves drafts that carry the logo, and sends it in the demo' {
        [void](ConvertTo-SmtpMigrationNoticeLogo -Path (New-TestPicture (Join-Path $script:dir 'a.jpg') 300 100) -OutFile $script:png)
        Set-SmtpMigrationNoticeLogo -Path $script:png
        Connect-SmtpMigrationDemo | Out-Null
        $targets = @(Import-SmtpMigrationTargets -Identity @($SmtpMigrationDemoIdentifiers -split "`r?`n"))
        $plan = Invoke-SmtpMigrationPreflight -Targets $targets -OldDomain 'old.example.com' -NewDomain 'new.example.gov'
        $out = Export-SmtpMigrationUserNotice -Rows $plan.Plan -OutputFolder (Join-Path $script:dir 'out')
        $eml = [IO.File]::ReadAllText(@(Get-ChildItem -LiteralPath $out.Folder -Filter *.eml)[0].FullName)
        $eml | Should -Match '(?m)^Content-Type: multipart/related; boundary='
        $eml | Should -Match '(?m)^Content-Type: multipart/alternative; boundary='
        $eml | Should -Match '(?m)^Content-ID: <notice-logo>'
        $eml | Should -Match '(?m)^Content-Type: image/png'
        $page = [IO.File]::ReadAllText(@(Get-ChildItem -LiteralPath $out.Folder -Filter *.html)[0].FullName)
        $page | Should -Match 'src="data:image/png;base64,'
        $page | Should -Not -Match 'cid:notice-logo'

        [void](Connect-SmtpMigrationMailSender)
        $log = Join-Path $script:dir 'sendlog.csv'
        $sent = @(Send-SmtpMigrationUserNotices -Rows $plan.Plan -Confirmation 'SEND' -LogPath $log)
        $sent.Count | Should -BeGreaterThan 0
        $mail = @(Get-SmtpMigrationFakeSentMail)
        $mail[-1].Logo | Should -BeTrue
        $mail[-1].Html | Should -Match 'cid:notice-logo'
    }
    It 'is gone from the notice once it is removed' {
        [void](ConvertTo-SmtpMigrationNoticeLogo -Path (New-TestPicture (Join-Path $script:dir 'a.jpg') 300 100) -OutFile $script:png)
        Set-SmtpMigrationNoticeLogo -Path $script:png
        Set-SmtpMigrationNoticeLogo
        (Get-SmtpMigrationUserNoticeText -Person $script:person).Html | Should -Not -Match '<img'
    }
}
