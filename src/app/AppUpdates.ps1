#Requires -Version 3.0
<#
.SYNOPSIS
    Update checks, downloads and verification for the SMTP Migration Utility.

.DESCRIPTION
    Dot-sourced by Start-SmtpMigrationGui.ps1. Everything here is plain logic so
    it can be unit-tested (tests\AppUpdates.Tests.ps1); the window draws the
    update card from the state these functions produce.

    Rules (docs/REPOSITORY_STANDARDS.md and AGENTS.md):
      - Nothing is downloaded or installed until the user clicks a button.
      - Only this repository's GitHub releases are trusted, over HTTPS.
      - A download is installed only if its SHA-256 matches the release digest,
        it is a 64-bit Windows executable with this app's name and the expected
        version, and (when the running copy is signed) it is signed by the same
        publisher. A matching hash alone is not proof of who published it.
      - A failed or offline check never says "up to date".
#>

Set-StrictMode -Version 2.0

$script:AppRepo = 'TechSavage1989/SMTP-Migration-Utility'
$script:AppRepoName = 'SMTP-Migration-Utility'
# The repository is moving from the TechSavage1989 account to the
# TechSavageWorks organization (same name). GitHub then redirects the old
# addresses and the release data names the new owner, so both owners are this
# app's repository. The feed above stays on the old address, which redirects.
$script:AppRepoOwners = @('TechSavage1989', 'TechSavageWorks')
$script:AppAssetName = 'SmtpMigrationUtility.exe'
$script:AppProductName = 'SMTP Migration Utility'
$script:AppReleasesUrl = 'https://github.com/' + $script:AppRepo + '/releases'
$script:AppLatestApi = 'https://api.github.com/repos/' + $script:AppRepo + '/releases/latest'
$script:AppCheckEvery = [TimeSpan]::FromMinutes(5)
$script:AppFocusAfter = [TimeSpan]::FromMinutes(2)
$script:AppManualCooldown = [TimeSpan]::FromSeconds(30)
$script:AppMaxDownloadBytes = 200MB

# -----------------------------------------------------------------------------
# Versions and URLs
# -----------------------------------------------------------------------------

function Test-AppVersionText {
    param([string]$Version)
    return [bool]($Version -match '^(0|[1-9]\d{0,4})\.(0|[1-9]\d{0,4})\.(0|[1-9]\d{0,4})$')
}

function Compare-AppVersion {
    # -1 if A is older than B, 0 if equal, 1 if newer. Only X.Y.Z is compared.
    param([string]$A, [string]$B)
    $pa = @(0, 0, 0); $pb = @(0, 0, 0)
    $i = 0
    foreach ($part in (($A -replace '^v', '') -replace '[-+].*$', '').Split('.')) { if ($i -lt 3) { $n = 0; [void][int]::TryParse($part, [ref]$n); $pa[$i] = $n }; $i++ }
    $i = 0
    foreach ($part in (($B -replace '^v', '') -replace '[-+].*$', '').Split('.')) { if ($i -lt 3) { $n = 0; [void][int]::TryParse($part, [ref]$n); $pb[$i] = $n }; $i++ }
    for ($i = 0; $i -lt 3; $i++) {
        if ($pa[$i] -lt $pb[$i]) { return -1 }
        if ($pa[$i] -gt $pb[$i]) { return 1 }
    }
    return 0
}

function Test-AppRepoPrefix {
    # True when Text starts with Before + '<owner>/SMTP-Migration-Utility/' + After
    # for one of this app's owners (case-insensitive, like GitHub).
    param([string]$Text, [string]$Before, [string]$After)
    if (-not $Text) { return $false }
    foreach ($owner in $script:AppRepoOwners) {
        if ($Text.StartsWith($Before + $owner + '/' + $script:AppRepoName + '/' + $After, [StringComparison]::OrdinalIgnoreCase)) { return $true }
    }
    return $false
}

function Test-AppTrustedUrl {
    # Only HTTPS URLs of this repository (and GitHub's release download hosts,
    # which release downloads redirect to) are ever fetched.
    param([string]$Url, [ValidateSet('Api', 'Download', 'Redirect')][string]$Kind)
    $uri = $null
    if (-not [Uri]::TryCreate($Url, [UriKind]::Absolute, [ref]$uri)) { return $false }
    if ($uri.Scheme -ne 'https' -or -not $uri.IsDefaultPort -or $uri.UserInfo) { return $false }
    $hostName = $uri.Host.ToLowerInvariant()
    $path = $uri.AbsolutePath
    switch ($Kind) {
        'Api' {
            # A moved repository's API answers with a redirect to /repositories/<id>/...
            if ($hostName -ne 'api.github.com') { return $false }
            return ((Test-AppRepoPrefix $path '/repos/' '') -or ($path -match '^/repositories/[0-9]+/releases/latest$'))
        }
        'Download' { return ($hostName -eq 'github.com' -and (Test-AppRepoPrefix $path '/' 'releases/download/')) }
        'Redirect' {
            if ($hostName -eq 'github.com' -and (Test-AppRepoPrefix $path '/' 'releases/download/')) { return $true }
            return ($hostName -eq 'objects.githubusercontent.com' -or $hostName -eq 'release-assets.githubusercontent.com')
        }
    }
    return $false
}

# -----------------------------------------------------------------------------
# Release data
# -----------------------------------------------------------------------------

function Get-AppProp {
    param($Object, [string]$Name)
    if ($null -eq $Object) { return $null }
    if ($Object -is [System.Collections.IDictionary]) { if ($Object.Contains($Name)) { return $Object[$Name] }; return $null }
    $p = $Object.PSObject.Properties[$Name]
    if ($p) { return $p.Value }
    return $null
}

function ConvertFrom-AppRelease {
    # Turns the GitHub "latest release" JSON into what the app needs, or a
    # result with Usable = $false and the reason.
    param($Release)
    $result = New-Object PSObject -Property @{
        Usable = $false; Reason = ''; Version = ''; Notes = ''; PublishedAt = ''; HtmlUrl = $script:AppReleasesUrl
        AssetUrl = ''; AssetSize = 0; Sha256 = ''; ShaAssetUrl = ''
    }
    if ($null -eq $Release) { $result.Reason = 'No release information.'; return $result }
    if ((Get-AppProp $Release 'draft') -eq $true -or (Get-AppProp $Release 'prerelease') -eq $true) { $result.Reason = 'The latest release is a draft or preview.'; return $result }
    $tag = [string](Get-AppProp $Release 'tag_name')
    $ver = $tag -replace '^v', ''
    if (-not (Test-AppVersionText $ver)) { $result.Reason = "Unexpected release tag '$tag'."; return $result }
    $result.Version = $ver
    $result.Notes = [string](Get-AppProp $Release 'body')
    $result.PublishedAt = [string](Get-AppProp $Release 'published_at')
    $html = [string](Get-AppProp $Release 'html_url')
    if (Test-AppRepoPrefix $html 'https://github.com/' 'releases/') { $result.HtmlUrl = $html }

    $exe = $null; $sha = $null
    foreach ($a in @(Get-AppProp $Release 'assets')) {
        if ($null -eq $a) { continue }
        $name = [string](Get-AppProp $a 'name')
        if ($name -ceq $script:AppAssetName) { $exe = $a }
        elseif ($name -ceq ($script:AppAssetName + '.sha256')) { $sha = $a }
    }
    if (-not $exe) { $result.Reason = "The release has no $($script:AppAssetName)."; return $result }
    $url = [string](Get-AppProp $exe 'browser_download_url')
    if (-not (Test-AppTrustedUrl -Url $url -Kind Download)) { $result.Reason = 'The release download is not from this app''s repository.'; return $result }
    $result.AssetUrl = $url
    $size = 0L; [void][long]::TryParse([string](Get-AppProp $exe 'size'), [ref]$size)
    if ($size -le 0 -or $size -gt $script:AppMaxDownloadBytes) { $result.Reason = 'The release file has an unexpected size.'; return $result }
    $result.AssetSize = $size
    $digest = [string](Get-AppProp $exe 'digest')
    if ($digest -match '^sha256:([0-9a-fA-F]{64})$') { $result.Sha256 = $Matches[1].ToLowerInvariant() }
    if ($sha) {
        $shaUrl = [string](Get-AppProp $sha 'browser_download_url')
        if (Test-AppTrustedUrl -Url $shaUrl -Kind Download) { $result.ShaAssetUrl = $shaUrl }
    }
    if (-not $result.Sha256 -and -not $result.ShaAssetUrl) { $result.Reason = 'The release has no SHA-256 digest, so the download could not be verified.'; return $result }
    $result.Usable = $true
    return $result
}

function ConvertFrom-AppShaFile {
    # Reads "<hex>  SmtpMigrationUtility.exe" or a bare hex digest.
    param([string]$Text)
    if ($Text -match '^\s*([0-9a-fA-F]{64})(\s+\*?(\S+))?\s*$') {
        if ($Matches[3] -and $Matches[3] -cne $script:AppAssetName) { return '' }
        return $Matches[1].ToLowerInvariant()
    }
    return ''
}

# -----------------------------------------------------------------------------
# Release notes: a tiny, safe Markdown subset. Everything is plain text; the
# window shows it with TextBlock runs, so notes can never inject markup.
# -----------------------------------------------------------------------------

function ConvertFrom-AppInlineMarkdown {
    param([string]$Text)
    $segments = New-Object System.Collections.Generic.List[object]
    # Links show their text only.
    $Text = [regex]::Replace($Text, '\[([^\]]+)\]\([^)]*\)', '$1')
    $pattern = '(\*\*[^*]+\*\*|`[^`]+`)'
    foreach ($part in [regex]::Split($Text, $pattern)) {
        if ($part -eq '') { continue }
        if ($part.StartsWith('**') -and $part.EndsWith('**') -and $part.Length -gt 4) {
            $segments.Add((New-Object PSObject -Property @{ Text = $part.Substring(2, $part.Length - 4); Bold = $true; Code = $false }))
        }
        elseif ($part.StartsWith('`') -and $part.EndsWith('`') -and $part.Length -gt 2) {
            $segments.Add((New-Object PSObject -Property @{ Text = $part.Substring(1, $part.Length - 2); Bold = $false; Code = $true }))
        }
        else {
            $segments.Add((New-Object PSObject -Property @{ Text = $part; Bold = $false; Code = $false }))
        }
    }
    return , $segments.ToArray()
}

function ConvertFrom-AppReleaseNotes {
    # Returns blocks: Kind = Heading | Bullet | Text, with inline Segments.
    param([string]$Markdown)
    $blocks = New-Object System.Collections.Generic.List[object]
    if (-not $Markdown) { return $blocks.ToArray() }
    foreach ($raw in ($Markdown -split "`r?`n")) {
        $line = $raw.TrimEnd()
        if ($line.Trim() -eq '' -or $line.Trim() -match '^(-{3,}|\*{3,})$' -or $line.Trim().StartsWith('<!--')) { continue }
        if ($line -match '^\s{0,3}#{1,6}\s+(.+)$') {
            $blocks.Add((New-Object PSObject -Property @{ Kind = 'Heading'; Segments = @(New-Object PSObject -Property @{ Text = ($Matches[1] -replace '[*`]', '').Trim().ToUpperInvariant(); Bold = $false; Code = $false }) }))
        }
        elseif ($line -match '^\s*[-*+]\s+(.+)$') {
            $blocks.Add((New-Object PSObject -Property @{ Kind = 'Bullet'; Segments = (ConvertFrom-AppInlineMarkdown $Matches[1]) }))
        }
        else {
            $blocks.Add((New-Object PSObject -Property @{ Kind = 'Text'; Segments = (ConvertFrom-AppInlineMarkdown $line.Trim()) }))
        }
    }
    return $blocks.ToArray()
}

function Get-AppReleaseHighlights {
    # Up to $Max bullets for the compact "What's new" card, and whether there is more.
    param([string]$Markdown, [int]$Max = 4)
    $all = @(ConvertFrom-AppReleaseNotes $Markdown)
    $bullets = @($all | Where-Object { $_.Kind -eq 'Bullet' })
    if ($bullets.Count -eq 0) { $bullets = @($all | Where-Object { $_.Kind -eq 'Text' }) }
    $shown = @($bullets | Select-Object -First $Max)
    return New-Object PSObject -Property @{ Items = $shown; HasMore = ($all.Count -gt $shown.Count); All = $all }
}

# -----------------------------------------------------------------------------
# Settings (per user, never beside the executable)
# -----------------------------------------------------------------------------

function Get-AppDefaultSettings {
    return @{ AutoCheck = $true; Theme = 'System'; PostponedVersion = ''; LastCheckUtc = ''; LastSuccessUtc = ''; ETag = ''; CachedRelease = ''; BackoffUntilUtc = ''; Form = @{}; ConfirmStyle = 'Typed'; GuideSeen = ''; ReportOrganization = ''; NoticeContact = ''; NoticeLogo = ''; Window = @{}; Layout = @{}; RunDeleteConfirm = 'Always'; BannerColor = 'Green'; AddressChoices = ''; SettingsVersion = '2' }
}

function Get-AppSettings {
    param([string]$DataRoot)
    $s = Get-AppDefaultSettings
    if (-not $DataRoot) { return $s }
    $file = Join-Path $DataRoot 'settings.json'
    try {
        if (Test-Path -LiteralPath $file) {
            $json = [System.IO.File]::ReadAllText($file) | ConvertFrom-Json
            foreach ($k in @($s.Keys)) {
                $v = Get-AppProp $json $k
                if ($null -eq $v) { continue }
                if ($k -eq 'Form' -or $k -eq 'Window' -or $k -eq 'Layout') {
                    $h = @{}
                    foreach ($p in $v.PSObject.Properties) { $h[$p.Name] = [string]$p.Value }
                    $s[$k] = $h
                }
                elseif ($k -eq 'AutoCheck') { $s.AutoCheck = [bool]$v }
                else { $s[$k] = [string]$v }
            }
        }
    }
    catch { }
    if (@('System', 'Light', 'Dark') -notcontains $s.Theme) { $s.Theme = 'System' }
    if (@('Typed', 'Tick') -notcontains $s.ConfirmStyle) { $s.ConfirmStyle = 'Typed' }
    if (@('Always', 'Multiple', 'Never') -notcontains $s.RunDeleteConfirm) { $s.RunDeleteConfirm = 'Always' }
    if ([string]$s.BannerColor -notmatch '^(Green|Blue|Red|Orange|Yellow|#[0-9a-fA-F]{6})$') { $s.BannerColor = 'Green' }
    $s.SettingsVersion = (Get-AppDefaultSettings).SettingsVersion
    return $s
}

function Save-AppSettings {
    param([string]$DataRoot, [hashtable]$Settings)
    if (-not $DataRoot) { return }
    try {
        if (-not (Test-Path -LiteralPath $DataRoot)) { New-Item -ItemType Directory -Path $DataRoot -Force | Out-Null }
        $file = Join-Path $DataRoot 'settings.json'
        $tmp = $file + '.tmp'
        # Merge, never replace: a setting this version does not know (written by a newer
        # version that is also installed or still open) is kept as it is.
        $all = @{}
        try {
            if (Test-Path -LiteralPath $file) {
                $old = [System.IO.File]::ReadAllText($file) | ConvertFrom-Json
                foreach ($p in $old.PSObject.Properties) { if (-not $Settings.ContainsKey($p.Name)) { $all[$p.Name] = $p.Value } }
            }
        }
        catch { }
        foreach ($k in @($Settings.Keys)) { $all[$k] = $Settings[$k] }
        [System.IO.File]::WriteAllText($tmp, (New-Object PSObject -Property $all | ConvertTo-Json -Depth 4), (New-Object System.Text.UTF8Encoding($false)))
        if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file -Force }
        Move-Item -LiteralPath $tmp -Destination $file -Force
    }
    catch { }
}

# -----------------------------------------------------------------------------
# Window position and size between runs
# -----------------------------------------------------------------------------

function Get-AppWindowPlacement {
    # Where to open the window, from the saved position and the screens that exist now.
    # $Saved: Left, Top, Width, Height (text, invariant) and State. $Screens: one
    # @{ Left; Top; Width; Height } per monitor's usable area. Returns $null when nothing
    # usable was saved, else @{ Left; Top; Width; Height; Maximized; Moved }. A window whose
    # monitor is gone is moved onto the first screen (Moved = $true).
    param([hashtable]$Saved, [object[]]$Screens, [double]$MinWidth = 760, [double]$MinHeight = 560)
    if ($null -eq $Saved -or @($Screens).Count -eq 0) { return $null }
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $n = @{}
    foreach ($k in @('Left', 'Top', 'Width', 'Height')) {
        $v = 0.0
        if (-not $Saved.ContainsKey($k) -or -not [double]::TryParse([string]$Saved[$k], [Globalization.NumberStyles]::Float, $inv, [ref]$v)) { return $null }
        if ([double]::IsNaN($v) -or [double]::IsInfinity($v)) { return $null }
        $n[$k] = $v
    }
    if ($n.Width -lt 100 -or $n.Height -lt 100) { return $null }
    $midX = $n.Left + ($n.Width / 2); $barY = $n.Top + 15
    $area = $null
    foreach ($s in @($Screens)) {
        if ($midX -ge $s.Left -and $midX -lt ($s.Left + $s.Width) -and $barY -ge $s.Top -and $barY -lt ($s.Top + $s.Height)) { $area = $s; break }
    }
    $moved = $false
    if ($null -eq $area) { $area = @($Screens)[0]; $moved = $true }
    $w = [Math]::Max([Math]::Min($n.Width, $area.Width), [Math]::Min($MinWidth, $area.Width))
    $h = [Math]::Max([Math]::Min($n.Height, $area.Height), [Math]::Min($MinHeight, $area.Height))
    $left = $n.Left; $top = $n.Top
    if ($moved) { $left = $area.Left + (($area.Width - $w) / 2); $top = $area.Top + (($area.Height - $h) / 2) }
    else {
        # Keep the whole window on its screen when it fits there.
        if ($left + $w -gt $area.Left + $area.Width) { $left = $area.Left + $area.Width - $w }
        if ($left -lt $area.Left) { $left = $area.Left }
        if ($top + $h -gt $area.Top + $area.Height) { $top = $area.Top + $area.Height - $h }
        if ($top -lt $area.Top) { $top = $area.Top }
    }
    return @{ Left = [Math]::Round($left); Top = [Math]::Round($top); Width = [Math]::Round($w); Height = [Math]::Round($h); Maximized = ([string]$Saved['State'] -eq 'Maximized'); Moved = $moved }
}

# -----------------------------------------------------------------------------
# When to check
# -----------------------------------------------------------------------------

function Test-AppShouldCheck {
    # Reason: Startup | Timer | Focus | Manual.
    param([hashtable]$Settings, [string]$Reason, [datetime]$NowUtc, [bool]$Online = $true, [bool]$InFlight = $false)
    if ($InFlight) { return $false }
    if ($Reason -ne 'Manual' -and -not $Settings.AutoCheck) { return $false }
    if (-not $Online) { return $false }
    $last = [datetime]::MinValue
    if ($Settings.LastCheckUtc) { [void][datetime]::TryParse($Settings.LastCheckUtc, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]'AdjustToUniversal,AssumeUniversal', [ref]$last) }
    $backoff = [datetime]::MinValue
    if ($Settings.BackoffUntilUtc) { [void][datetime]::TryParse($Settings.BackoffUntilUtc, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]'AdjustToUniversal,AssumeUniversal', [ref]$backoff) }
    if ($NowUtc -lt $backoff) { return $false }
    $since = $NowUtc - $last
    switch ($Reason) {
        'Startup' { return $true }
        'Timer' { return ($since -ge $script:AppCheckEvery) }
        'Focus' { return ($since -ge $script:AppFocusAfter) }
        'Manual' { return ($since -ge $script:AppManualCooldown) }
    }
    return $false
}

function Get-AppBackoffUntil {
    # From a rate-limited response: Retry-After seconds, or X-RateLimit-Reset (epoch), else 15 minutes.
    param([datetime]$NowUtc, [string]$RetryAfter, [string]$RateLimitReset)
    $n = 0
    if ($RetryAfter -and [int]::TryParse($RetryAfter, [ref]$n) -and $n -gt 0) { return $NowUtc.AddSeconds([Math]::Min($n, 86400)) }
    $epoch = 0L
    if ($RateLimitReset -and [long]::TryParse($RateLimitReset, [ref]$epoch) -and $epoch -gt 0) {
        $t = (New-Object DateTime 1970, 1, 1, 0, 0, 0, ([DateTimeKind]::Utc)).AddSeconds($epoch)
        if ($t -gt $NowUtc) { return $t }
    }
    return $NowUtc.AddMinutes(15)
}

# -----------------------------------------------------------------------------
# Background work (a separate runspace, so the window never freezes)
# -----------------------------------------------------------------------------

$script:AppCheckJob = {
    param([string]$Url, [string]$ETag, [string]$UserAgent)
    $r = @{ Status = 0; Body = ''; ETag = ''; RetryAfter = ''; RateLimitReset = ''; Error = '' }
    # Only this repository's API is asked. Redirects are followed by hand, at
    # most two, and every address is checked first: once the repository has
    # moved to TechSavageWorks, GitHub answers the old address with a 301 to
    # /repositories/<id>/releases/latest. (Same rule as Test-AppTrustedUrl -Kind Api;
    # this runs in its own runspace, so it carries its own copy.)
    $allowed = { param($u) $u.Scheme -eq 'https' -and $u.IsDefaultPort -and -not $u.UserInfo -and $u.Host -eq 'api.github.com' -and (
            $u.AbsolutePath -match '^/repos/(TechSavage1989|TechSavageWorks)/SMTP-Migration-Utility/' -or
            $u.AbsolutePath -match '^/repositories/[0-9]+/releases/latest$') }
    try {
        try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]3072 } catch { }
        $u = [Uri]$Url
        for ($hop = 0; ; $hop++) {
            if (-not (& $allowed $u)) { throw "Refused to ask $($u.Host) for updates." }
            $req = [Net.HttpWebRequest]::Create($u)
            $req.Method = 'GET'
            $req.UserAgent = $UserAgent
            $req.Accept = 'application/vnd.github+json'
            $req.Timeout = 20000
            $req.ReadWriteTimeout = 20000
            $req.AllowAutoRedirect = $false
            if ($ETag) { $req.Headers['If-None-Match'] = $ETag }
            $resp = $null
            try { $resp = $req.GetResponse() }
            catch [Net.WebException] {
                if ($_.Exception.Response) { $resp = $_.Exception.Response } else { throw }
            }
            $code = [int]$resp.StatusCode
            if (@(301, 302, 307, 308) -contains $code) {
                $loc = [string]$resp.Headers['Location']
                $resp.Close()
                if (-not $loc) { throw 'The update server sent a redirect without an address.' }
                if ($hop -ge 2) { throw 'Too many redirects.' }
                $u = New-Object Uri($u, $loc)
                continue
            }
            try {
                $r.Status = $code
                $r.ETag = [string]$resp.Headers['ETag']
                $r.RetryAfter = [string]$resp.Headers['Retry-After']
                $r.RateLimitReset = [string]$resp.Headers['X-RateLimit-Reset']
                if ($r.Status -eq 200) {
                    $reader = New-Object IO.StreamReader($resp.GetResponseStream(), [Text.Encoding]::UTF8)
                    $r.Body = $reader.ReadToEnd()
                    $reader.Close()
                }
            }
            finally { $resp.Close() }
            break
        }
    }
    catch { $r.Error = $_.Exception.Message }
    return $r
}

$script:AppDownloadJob = {
    param([string]$Url, [string]$ShaUrl, [string]$Dest, [long]$ExpectedSize, [string]$UserAgent, $Sync)
    $allowed = { param($u) $u.Scheme -eq 'https' -and $u.IsDefaultPort -and (
            ($u.Host -eq 'github.com' -and $u.AbsolutePath -match '^/(TechSavage1989|TechSavageWorks)/SMTP-Migration-Utility/releases/download/') -or
            $u.Host -eq 'objects.githubusercontent.com' -or $u.Host -eq 'release-assets.githubusercontent.com') }
    function Get-Response([string]$Start) {
        # Follows redirects by hand so every hop is checked against the allowlist.
        $u = [Uri]$Start
        for ($hop = 0; $hop -lt 6; $hop++) {
            if (-not (& $allowed $u)) { throw "Refused to download from $($u.Host)." }
            $req = [Net.HttpWebRequest]::Create($u)
            $req.UserAgent = $UserAgent
            $req.Timeout = 30000
            $req.ReadWriteTimeout = 60000
            $req.AllowAutoRedirect = $false
            $resp = $null
            try { $resp = $req.GetResponse() }
            catch [Net.WebException] { if ($_.Exception.Response) { $resp = $_.Exception.Response } else { throw } }
            $code = [int]$resp.StatusCode
            if ($code -ge 300 -and $code -lt 400) {
                $loc = [string]$resp.Headers['Location']
                $resp.Close()
                $u = New-Object Uri($u, $loc)
                continue
            }
            if ($code -ne 200) { $resp.Close(); throw "The server answered $code." }
            return $resp
        }
        throw 'Too many redirects.'
    }
    try {
        try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]3072 } catch { }
        if ($ShaUrl) {
            $resp = Get-Response $ShaUrl
            $reader = New-Object IO.StreamReader($resp.GetResponseStream())
            $text = $reader.ReadToEnd(); $reader.Close(); $resp.Close()
            if ($text.Length -gt 1000) { throw 'The checksum file is too large.' }
            $Sync.ShaText = $text
        }
        $resp = Get-Response $Url
        try {
            $total = $resp.ContentLength
            if ($total -gt 0 -and $total -ne $ExpectedSize) { throw 'The download size does not match the release.' }
            $Sync.Total = $ExpectedSize
            $partial = $Dest + '.partial'
            $out = [IO.File]::Create($partial)
            try {
                $in = $resp.GetResponseStream()
                $buf = New-Object byte[] 65536
                $done = 0L
                while (($n = $in.Read($buf, 0, $buf.Length)) -gt 0) {
                    if ($Sync.Cancel) { throw 'Cancelled.' }
                    $done += $n
                    if ($done -gt $ExpectedSize) { throw 'The download is larger than the release says.' }
                    $out.Write($buf, 0, $n)
                    $Sync.Done = $done
                }
            }
            finally { $out.Close() }
            if ($done -ne $ExpectedSize) { throw 'The download was incomplete.' }
            if (Test-Path -LiteralPath $Dest) { Remove-Item -LiteralPath $Dest -Force }
            Move-Item -LiteralPath $partial -Destination $Dest
        }
        finally { $resp.Close() }
        $Sync.Result = 'OK'
    }
    catch {
        $Sync.Error = $_.Exception.Message
        $Sync.Result = 'Error'
        try { Remove-Item -LiteralPath ($Dest + '.partial') -Force -ErrorAction SilentlyContinue } catch { }
    }
}

function Start-AppJob {
    param([scriptblock]$ScriptBlock, [object[]]$ArgumentList)
    $rs = [RunspaceFactory]::CreateRunspace()
    $rs.ApartmentState = 'STA'
    $rs.Open()
    $ps = [PowerShell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript($ScriptBlock.ToString())
    foreach ($a in $ArgumentList) { [void]$ps.AddArgument($a) }
    return @{ PowerShell = $ps; Handle = $ps.BeginInvoke(); Runspace = $rs }
}

function Receive-AppJob {
    # Returns $null while running, otherwise the job's output (and disposes it).
    param([hashtable]$Job)
    if (-not $Job.Handle.IsCompleted) { return $null }
    $out = $null
    try { $out = $Job.PowerShell.EndInvoke($Job.Handle) } catch { $out = @(@{ Status = 0; Error = $_.Exception.Message }) }
    try { $Job.PowerShell.Dispose(); $Job.Runspace.Close() } catch { }
    if ($null -eq $out -or @($out).Count -eq 0) { return @{ Status = 0; Error = 'No result.' } }
    return @($out)[-1]
}

# -----------------------------------------------------------------------------
# Verifying a download
# -----------------------------------------------------------------------------

function Get-AppFileSha256 {
    # Get-FileHash needs PowerShell 4; this works on 3.0.
    param([string]$Path)
    $sha = [Security.Cryptography.SHA256]::Create()
    $fs = [IO.File]::OpenRead($Path)
    try { return (-join ($sha.ComputeHash($fs) | ForEach-Object { $_.ToString('x2') })) }
    finally { $fs.Close(); $sha.Dispose() }
}

function Test-AppPeHeader {
    param([string]$Path)
    $fs = [IO.File]::OpenRead($Path)
    try {
        $head = New-Object byte[] 1024
        if ($fs.Read($head, 0, 1024) -lt 1024) { return $false }
        if ($head[0] -ne 0x4D -or $head[1] -ne 0x5A) { return $false }
        $off = [BitConverter]::ToInt32($head, 0x3C)
        if ($off -le 0 -or $off + 6 -gt 1024) { return $false }
        if ($head[$off] -ne 0x50 -or $head[$off + 1] -ne 0x45 -or $head[$off + 2] -ne 0 -or $head[$off + 3] -ne 0) { return $false }
        return ([BitConverter]::ToUInt16($head, $off + 4) -eq 0x8664)
    }
    finally { $fs.Close() }
}

function Test-AppStagedUpdate {
    # Returns '' when the download may be installed, otherwise the reason.
    param([string]$Path, [string]$ExpectedSha256, [string]$ShaFileText, [string]$Version, [string]$LauncherPath)
    if (-not (Test-Path -LiteralPath $Path)) { return 'The download is missing.' }
    $expected = $ExpectedSha256
    if ($ShaFileText) {
        $fromFile = ConvertFrom-AppShaFile $ShaFileText
        if (-not $fromFile) { return 'The release checksum file could not be read.' }
        if ($expected -and $expected -ne $fromFile) { return 'The release checksums disagree.' }
        $expected = $fromFile
    }
    if (-not $expected) { return 'There is no SHA-256 digest to check the download against.' }
    if ((Get-AppFileSha256 $Path) -ne $expected.ToLowerInvariant()) { return 'The download does not match the release''s SHA-256 digest.' }
    if (-not (Test-AppPeHeader $Path)) { return 'The download is not a 64-bit Windows program.' }
    $info = [Diagnostics.FileVersionInfo]::GetVersionInfo($Path)
    if ($info.ProductName -cne $script:AppProductName) { return "The download is '$($info.ProductName)', not $($script:AppProductName)." }
    if ($info.FileVersion -cne $Version) { return "The download is version $($info.FileVersion), not $Version." }
    if ($LauncherPath -and (Test-Path -LiteralPath $LauncherPath)) {
        $mine = Get-AuthenticodeSignature -FilePath $LauncherPath
        if ($mine.Status -eq 'Valid') {
            $theirs = Get-AuthenticodeSignature -FilePath $Path
            if ($theirs.Status -ne 'Valid') { return "The download is not validly signed ($($theirs.Status))." }
            if ($theirs.SignerCertificate.Subject -cne $mine.SignerCertificate.Subject) { return 'The download is signed by a different publisher.' }
        }
    }
    return ''
}

function Format-AppSize {
    param([long]$Bytes)
    if ($Bytes -ge 1MB) { return ('{0:0.0} MB' -f ($Bytes / 1MB)) }
    if ($Bytes -ge 1KB) { return ('{0:0} KB' -f ($Bytes / 1KB)) }
    return "$Bytes bytes"
}
