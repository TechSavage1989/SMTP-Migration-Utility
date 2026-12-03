# -----------------------------------------------------------------------------
# A notice on outgoing mail: one Exchange Online mail flow rule that adds a short banner to
# messages people with a changed address send to anyone outside the organization, telling the
# reader the address is new.
#
# This is a change to Exchange Online, so it follows the app's whole safety path: read first
# (no changes), a backup file before every write, the exact confirmation word, a re-check just
# before writing, a check afterwards, and an undo from the backup. Only the one rule this app
# created (by its name and its comment) is ever changed or removed.
# -----------------------------------------------------------------------------

$script:BannerRuleName = 'SMTP Migration Utility: address change notice'
$script:BannerComment = 'Created by SMTP Migration Utility.'
$script:BannerMarker = 'Address change notice'
$script:BannerCommandHook = $null
# The colours the notice can have: a bar (Accent) beside a light tint (Background). Green is
# the first one and what the notice had before there was a choice.
$script:BannerColors = @(
    @{ Name = 'Green'; Accent = '#0f8a7a'; Background = '#e6f6f3' },
    @{ Name = 'Blue'; Accent = '#1d6fd6'; Background = '#e6f0fc' },
    @{ Name = 'Red'; Accent = '#c62828'; Background = '#fdeaea' },
    @{ Name = 'Orange'; Accent = '#d9730d'; Background = '#fdeede' },
    @{ Name = 'Yellow'; Accent = '#c79a00'; Background = '#fff7d6' }
)

function Get-SmtpMigrationBannerColors {
    <#
    .SYNOPSIS
        The named colours of the notice on outgoing mail: Name, Accent (the bar) and Background.
    #>
    foreach ($c in $script:BannerColors) { [pscustomobject]@{ Name = [string]$c.Name; Accent = [string]$c.Accent; Background = [string]$c.Background } }
}

function Get-SmtpMigrationBannerPalette {
    <#
    .SYNOPSIS
        The colours for one choice: a name (Green, Blue, Red, Orange, Yellow) or your own colour
        as # and six characters, for example #7a3fd1. Your own colour becomes the bar, and a
        light tint of it the background. Anything else is refused, because the value goes into
        the message.
    .OUTPUTS
        Name (a named colour, or Custom), Accent, Background, Text.
    #>
    param([string]$Color)
    if (-not $Color -or -not $Color.Trim()) { $Color = 'Green' }
    $Color = $Color.Trim()
    $text = '#14213d'
    foreach ($c in $script:BannerColors) {
        if ([string]$c.Name -eq $Color -or [string]$c.Accent -eq $Color.ToLowerInvariant()) { return [pscustomobject]@{ Name = [string]$c.Name; Accent = [string]$c.Accent; Background = [string]$c.Background; Text = $text } }
    }
    if ($Color -notmatch '^#[0-9a-fA-F]{6}$') { throw 'That is not a colour. Choose one of the colours, or type a colour code: # and six characters (0 to 9, a to f), for example #7a3fd1.' }
    $hex = $Color.Substring(1).ToLowerInvariant()
    $tint = ''
    foreach ($i in @(0, 2, 4)) {
        $v = [Convert]::ToInt32($hex.Substring($i, 2), 16)
        $tint += ([int][Math]::Round(255 - ((255 - $v) * 0.12))).ToString('x2')
    }
    return [pscustomobject]@{ Name = 'Custom'; Accent = "#$hex"; Background = "#$tint"; Text = $text }
}

function Get-MigBannerColorOf {
    # The colour choice a notice was made with, read back from its HTML: a name, or a colour code.
    param([string]$Html)
    $m = [regex]::Match([string]$Html, 'bgcolor="(#[0-9a-fA-F]{6})"')
    if (-not $m.Success) { return 'Green' }
    $p = Get-SmtpMigrationBannerPalette -Color $m.Groups[1].Value
    if ($p.Name -eq 'Custom') { return [string]$p.Accent }
    return [string]$p.Name
}

function Assert-MigBannerConnected {
    if (-not $script:Cloud.Connected) { throw 'Connect to Exchange Online first (Step 1). The notice on outgoing mail is an Exchange Online mail flow rule.' }
}

function Get-SmtpMigrationBannerHtml {
    <#
    .SYNOPSIS
        The banner as HTML (one small table with inline styles, every value escaped) and the
        default wording. Exchange accepts at most 5000 characters.
    #>
    param([Parameter(Mandatory = $true)][string]$NewDomain, [string]$OldDomain, [string]$Text, [string]$Color)
    $new = '@' + $NewDomain.Trim().TrimStart('@')
    $p = Get-SmtpMigrationBannerPalette -Color $Color
    if (-not $Text -or -not $Text.Trim()) {
        $Text = "The sender of this message has a new email address ending in $new"
        if ($OldDomain) { $Text += " (it used to end in @$($OldDomain.Trim().TrimStart('@')))" }
        $Text += '. Please use the new address from now on and update it in your contacts and address books.'
    }
    $html = '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin:0 0 12px 0;"><tr>' +
        '<td width="4" bgcolor="' + $p.Accent + '" style="width:4px;background-color:' + $p.Accent + ';font-size:1px;line-height:1px;">&nbsp;</td>' +
        '<td bgcolor="' + $p.Background + '" style="background-color:' + $p.Background + ';padding:10px 14px;font-family:''Segoe UI'',Arial,sans-serif;font-size:13px;line-height:19px;color:' + $p.Text + ';">' +
        '<span style="font-weight:bold;">' + $script:BannerMarker + '</span><br>' + (ConvertTo-MigHtmlText $Text.Trim()) + '</td></tr></table>'
    if ($html.Length -gt 5000) { throw "The notice is $($html.Length) characters long. Exchange allows 5000: shorten the text." }
    return [pscustomobject]@{ Html = $html; Text = $Text.Trim(); Marker = $script:BannerMarker; Palette = $p }
}

function Get-SmtpMigrationBannerSettings {
    <#
    .SYNOPSIS
        Works out the mail flow rule from your choices, without connecting or changing anything.
    .PARAMETER Scope
        Domain: everyone who sends from the new domain. Group: only the members of one group.
    .PARAMETER Location
        Top or Bottom of the message.
    .PARAMETER Color
        Green (the default), Blue, Red, Orange, Yellow, or your own colour such as #7a3fd1.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$NewDomain, [string]$OldDomain,
        [ValidateSet('Domain', 'Group')][string]$Scope = 'Domain', [string]$Group,
        [ValidateSet('Top', 'Bottom')][string]$Location = 'Top',
        [string]$Text, $Start, $End, [string]$Color
    )
    $new = (ConvertTo-SmtpMigrationDomain -Domain $NewDomain)
    if (-not $new) { throw 'The new domain is needed for the notice.' }
    if ($Scope -eq 'Group' -and (-not $Group -or -not $Group.Trim())) { throw 'Type the email address of the group whose members get the notice.' }
    $startDate = $null; $endDate = $null
    if ($null -ne $Start -and "$Start" -ne '') { $startDate = ([datetime]$Start).Date }
    if ($null -ne $End -and "$End" -ne '') { $endDate = ([datetime]$End).Date }
    if ($null -ne $startDate -and $null -ne $endDate -and $endDate -le $startDate) { throw 'The last day must be after the first day.' }
    $banner = Get-SmtpMigrationBannerHtml -NewDomain $new -OldDomain $OldDomain -Text $Text -Color $Color
    return @{
        Name                                = $script:BannerRuleName
        Comments                            = "$($script:BannerComment) Tells outside recipients that addresses now end in @$new."
        SentToScope                         = 'NotInOrganization'
        ApplyHtmlDisclaimerLocation         = $(if ($Location -eq 'Bottom') { 'Append' } else { 'Prepend' })
        ApplyHtmlDisclaimerText             = [string]$banner.Html
        ApplyHtmlDisclaimerFallbackAction   = 'Wrap'
        ExceptIfSubjectOrBodyContainsWords  = @($script:BannerMarker)
        SenderDomainIs                      = $(if ($Scope -eq 'Domain') { @($new) } else { @() })
        FromMemberOf                        = $(if ($Scope -eq 'Group') { @($Group.Trim()) } else { @() })
        ActivationDate                      = $startDate
        ExpiryDate                          = $endDate
        Enabled                             = $true
    }
}

function ConvertTo-MigBannerSnapshot {
    # A rule as Exchange (or the demo) returns it, as the same table of settings the app writes.
    param($Rule)
    if ($null -eq $Rule) { return $null }
    if ($Rule -is [hashtable]) { return $Rule.Clone() }
    $list = { param($v) @(@($v) | Where-Object { $null -ne $_ -and "$_" -ne '' } | ForEach-Object { [string]$_ }) }
    $state = [string](Get-MigProp $Rule 'State')
    return @{
        Name                                = [string](Get-MigProp $Rule 'Name')
        Comments                            = [string](Get-MigProp $Rule 'Comments')
        SentToScope                         = [string](Get-MigProp $Rule 'SentToScope')
        ApplyHtmlDisclaimerLocation         = [string](Get-MigProp $Rule 'ApplyHtmlDisclaimerLocation')
        ApplyHtmlDisclaimerText             = [string](Get-MigProp $Rule 'ApplyHtmlDisclaimerText')
        ApplyHtmlDisclaimerFallbackAction   = [string](Get-MigProp $Rule 'ApplyHtmlDisclaimerFallbackAction')
        ExceptIfSubjectOrBodyContainsWords  = (& $list (Get-MigProp $Rule 'ExceptIfSubjectOrBodyContainsWords'))
        SenderDomainIs                      = (& $list (Get-MigProp $Rule 'SenderDomainIs'))
        FromMemberOf                        = (& $list (Get-MigProp $Rule 'FromMemberOf'))
        ActivationDate                      = (Get-MigProp $Rule 'ActivationDate')
        ExpiryDate                          = (Get-MigProp $Rule 'ExpiryDate')
        Enabled                             = ($state -ne 'Disabled')
        WhenChanged                         = [string](Get-MigProp $Rule 'WhenChanged')
    }
}

function Invoke-MigBannerCommand {
    # The only place that talks to Exchange Online about the rule (or to the demo's stand-in).
    param([ValidateSet('Get', 'New', 'Set', 'Remove')][string]$Verb, [hashtable]$Settings)
    Assert-MigBannerConnected
    $name = $script:BannerRuleName
    if ($script:Fake) {
        if (-not $script:Fake.ContainsKey('TransportRules')) { $script:Fake.TransportRules = @{}; $script:Fake.TransportRuleStamp = 0 }
        $rules = $script:Fake.TransportRules
        if ($script:Fake.FailOn.ContainsKey("banner|$Verb")) { $script:Fake.FailOn.Remove("banner|$Verb"); throw 'Simulated Exchange Online failure.' }
        switch ($Verb) {
            'Get' { if ($rules.ContainsKey($name)) { return $rules[$name].Clone() } else { return $null } }
            'Remove' { $rules.Remove($name); $script:Fake.WriteCount++; return }
            default {
                $copy = $Settings.Clone(); $copy.Name = $name
                $script:Fake.TransportRuleStamp++
                $copy.WhenChanged = "demo-change-$($script:Fake.TransportRuleStamp)"
                $rules[$name] = $copy; $script:Fake.WriteCount++
                return
            }
        }
    }
    if ($script:BannerCommandHook) { return (& $script:BannerCommandHook $Verb $Settings) }
    switch ($Verb) {
        'Get' { return @(Get-TransportRule -Identity $name -ErrorAction SilentlyContinue)[0] }
        'Remove' { Remove-TransportRule -Identity $name -Confirm:$false -ErrorAction Stop; return }
        default {
            $p = @{}
            foreach ($k in @('Comments', 'SentToScope', 'ApplyHtmlDisclaimerLocation', 'ApplyHtmlDisclaimerText', 'ApplyHtmlDisclaimerFallbackAction', 'ExceptIfSubjectOrBodyContainsWords')) { $p[$k] = $Settings[$k] }
            # A condition or date that is not wanted is cleared ($null), so an update can switch
            # between "everyone on the domain" and "members of a group" and drop a date.
            foreach ($k in @('SenderDomainIs', 'FromMemberOf')) { if (@($Settings[$k]).Count -gt 0) { $p[$k] = @($Settings[$k]) } elseif ($Verb -eq 'Set') { $p[$k] = $null } }
            foreach ($k in @('ActivationDate', 'ExpiryDate')) { if ($null -ne $Settings[$k]) { $p[$k] = [datetime]$Settings[$k] } elseif ($Verb -eq 'Set') { $p[$k] = $null } }
            if ($Verb -eq 'New') { New-TransportRule -Name $name -Enabled ([bool]$Settings.Enabled) @p -ErrorAction Stop | Out-Null }
            else {
                Set-TransportRule -Identity $name @p -Confirm:$false -ErrorAction Stop
                if ([bool]$Settings.Enabled) { Enable-TransportRule -Identity $name -Confirm:$false -ErrorAction Stop }
                else { Disable-TransportRule -Identity $name -Confirm:$false -ErrorAction Stop }
            }
        }
    }
}

function Get-SmtpMigrationBannerRule {
    <#
    .SYNOPSIS
        Reads the notice rule from Exchange Online (read-only). Returns nothing when there is none.
    .OUTPUTS
        Exists, Ours (this app created it), Enabled, Location (Top/Bottom), Scope, Domain, Group,
        Start, End, Color, Html, Stamp (changes whenever the rule changes) and Settings.
    #>
    $snap = ConvertTo-MigBannerSnapshot (Invoke-MigBannerCommand -Verb Get)
    if ($null -eq $snap) { return $null }
    $domains = @($snap.SenderDomainIs); $groups = @($snap.FromMemberOf)
    return [pscustomobject]@{
        Exists   = $true
        Ours     = ([string]$snap.Comments).StartsWith($script:BannerComment)
        Enabled  = [bool]$snap.Enabled
        Location = $(if ([string]$snap.ApplyHtmlDisclaimerLocation -eq 'Append') { 'Bottom' } else { 'Top' })
        Scope    = $(if ($groups.Count -gt 0) { 'Group' } else { 'Domain' })
        Domain   = ($domains -join ', ')
        Group    = ($groups -join ', ')
        Start    = $snap.ActivationDate
        End      = $snap.ExpiryDate
        Html     = [string]$snap.ApplyHtmlDisclaimerText
        Color    = $(try { Get-MigBannerColorOf ([string]$snap.ApplyHtmlDisclaimerText) } catch { 'Green' })
        Stamp    = (Get-MigBannerStamp $snap)
        Settings = $snap
    }
}

function Get-MigBannerStamp {
    # A short text that is different whenever the rule is different ('' when there is no rule).
    param($Snapshot)
    if ($null -eq $Snapshot) { return '' }
    $parts = @(
        [string]$Snapshot.WhenChanged, [string]$Snapshot.ApplyHtmlDisclaimerLocation, [string]([string]$Snapshot.ApplyHtmlDisclaimerText).Length, [string]([regex]::Match([string]$Snapshot.ApplyHtmlDisclaimerText, 'bgcolor="([^"]*)"').Groups[1].Value),
        (@($Snapshot.SenderDomainIs) -join ','), (@($Snapshot.FromMemberOf) -join ','), [string]$Snapshot.ActivationDate, [string]$Snapshot.ExpiryDate, [string]$Snapshot.Enabled
    )
    return ($parts -join '|')
}

function Save-MigBannerBackup {
    # Written before every change: what the rule was, and what it is about to become.
    param([string]$Folder, [string]$Action, $Before, $After)
    if (-not $Folder) { throw 'A folder for the backup is needed before the rule is changed.' }
    $dir = Join-Path $Folder ('Banner-' + (Get-Date).ToString('yyyyMMdd-HHmmss'))
    $n = 1
    while (Test-Path -LiteralPath $dir) { $n++; $dir = Join-Path $Folder ('Banner-' + (Get-Date).ToString('yyyyMMdd-HHmmss') + "-$n") }
    New-Item -ItemType Directory -Path $dir -Force | Out-Null
    $flat = {
        param($s)
        if ($null -eq $s) { return $null }
        $o = @{}
        foreach ($k in @($s.Keys)) {
            $v = $s[$k]
            if ($v -is [datetime]) { $o[$k] = $v.ToString('o') }
            elseif ($v -is [System.Array]) { $o[$k] = @($v | ForEach-Object { [string]$_ }) }
            elseif ($v -is [bool]) { $o[$k] = $v }
            elseif ($null -eq $v) { $o[$k] = $null }
            else { $o[$k] = [string]$v }
        }
        $o
    }
    $doc = @{ Kind = 'BannerRule'; Time = (Get-Date).ToString('s'); Action = $Action; RuleName = $script:BannerRuleName; Before = (& $flat $Before); After = (& $flat $After); Undone = '' }
    $path = Join-Path $dir 'Banner-Backup.json'
    [System.IO.File]::WriteAllText($path, (New-Object PSObject -Property $doc | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding($false)))
    return $path
}

function Read-MigBannerSettings {
    # A saved table of settings (from JSON) back into what the rule commands take.
    param($Saved)
    if ($null -eq $Saved) { return $null }
    $s = @{}
    foreach ($p in $Saved.PSObject.Properties) { $s[$p.Name] = $p.Value }
    foreach ($k in @('ExceptIfSubjectOrBodyContainsWords', 'SenderDomainIs', 'FromMemberOf')) {
        $v = $(if ($s.ContainsKey($k)) { $s[$k] } else { $null })
        # Some PowerShell versions save an array as { value, Count }.
        if ($null -ne $v -and $v.PSObject.Properties['value']) { $v = $v.value }
        $s[$k] = @(@($v) | Where-Object { $null -ne $_ -and "$_" -ne '' } | ForEach-Object { [string]$_ })
    }
    foreach ($k in @('ActivationDate', 'ExpiryDate')) {
        $v = $(if ($s.ContainsKey($k)) { $s[$k] } else { $null })
        $s[$k] = $(if ($null -ne $v -and "$v" -ne '') { [datetime]$v } else { $null })
    }
    $s.Enabled = $(if ($s.ContainsKey('Enabled')) { [bool]$s.Enabled } else { $true })
    return $s
}

function Test-MigBannerMatches {
    # After a write: does the rule in Exchange now say what was asked for?
    param($Wanted)
    $now = ConvertTo-MigBannerSnapshot (Invoke-MigBannerCommand -Verb Get)
    if ($null -eq $Wanted) { return ($null -eq $now) }
    if ($null -eq $now) { return $false }
    return ([string]$now.ApplyHtmlDisclaimerText -eq [string]$Wanted.ApplyHtmlDisclaimerText -and
        [string]$now.ApplyHtmlDisclaimerLocation -eq [string]$Wanted.ApplyHtmlDisclaimerLocation -and
        [string]$now.SentToScope -eq 'NotInOrganization' -and
        (@($now.SenderDomainIs) -join ',') -eq (@($Wanted.SenderDomainIs) -join ',') -and
        @($now.FromMemberOf).Count -eq @($Wanted.FromMemberOf).Count)
}

function Set-SmtpMigrationBannerRule {
    <#
    .SYNOPSIS
        Creates the notice rule, or updates the one this app created. Needs the word APPLY,
        saves a backup first, and refuses when the rule changed since you looked at it.
    .PARAMETER ExpectedStamp
        The Stamp of Get-SmtpMigrationBannerRule from the preview ('' when there was no rule).
    .OUTPUTS
        Result (CREATED or UPDATED), BackupPath, Verified.
    #>
    param(
        [Parameter(Mandatory = $true)][hashtable]$Settings,
        [Parameter(Mandatory = $true)][string]$Confirmation,
        [Parameter(Mandatory = $true)][string]$BackupFolder,
        [AllowEmptyString()][string]$ExpectedStamp = ''
    )
    if ($Confirmation -cne 'APPLY') { throw 'The change was not confirmed. Nothing was changed.' }
    Assert-MigBannerConnected
    $before = ConvertTo-MigBannerSnapshot (Invoke-MigBannerCommand -Verb Get)
    if ($null -ne $before -and -not ([string]$before.Comments).StartsWith($script:BannerComment)) { throw "A mail flow rule named '$($script:BannerRuleName)' exists that this app did not create. It was left alone. Rename or remove it in the Exchange admin center first." }
    if ((Get-MigBannerStamp $before) -ne $ExpectedStamp) { throw 'The rule in Exchange Online changed since you looked at it. Nothing was changed: look at it again first.' }
    $action = $(if ($null -eq $before) { 'Create' } else { 'Update' })
    $backup = Save-MigBannerBackup -Folder $BackupFolder -Action $action -Before $before -After $Settings
    Invoke-MigBannerCommand -Verb $(if ($null -eq $before) { 'New' } else { 'Set' }) -Settings $Settings
    $verified = Test-MigBannerMatches $Settings
    return [pscustomobject]@{ Status = $(if ($verified) { 'OK' } else { 'WARN' }); Result = $(if ($null -eq $before) { 'CREATED' } else { 'UPDATED' }); BackupPath = $backup; Verified = $verified }
}

function Remove-SmtpMigrationBannerRule {
    <#
    .SYNOPSIS
        Removes the notice rule this app created. Needs the word APPLY and saves a backup first,
        so the rule can be put back.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$Confirmation,
        [Parameter(Mandatory = $true)][string]$BackupFolder,
        [AllowEmptyString()][string]$ExpectedStamp = ''
    )
    if ($Confirmation -cne 'APPLY') { throw 'The change was not confirmed. Nothing was changed.' }
    Assert-MigBannerConnected
    $before = ConvertTo-MigBannerSnapshot (Invoke-MigBannerCommand -Verb Get)
    if ($null -eq $before) { throw 'There is no notice rule to remove.' }
    if (-not ([string]$before.Comments).StartsWith($script:BannerComment)) { throw "The mail flow rule named '$($script:BannerRuleName)' was not created by this app. It was left alone." }
    if ((Get-MigBannerStamp $before) -ne $ExpectedStamp) { throw 'The rule in Exchange Online changed since you looked at it. Nothing was changed: look at it again first.' }
    $backup = Save-MigBannerBackup -Folder $BackupFolder -Action 'Remove' -Before $before -After $null
    Invoke-MigBannerCommand -Verb Remove
    $verified = Test-MigBannerMatches $null
    return [pscustomobject]@{ Status = $(if ($verified) { 'OK' } else { 'WARN' }); Result = 'REMOVED'; BackupPath = $backup; Verified = $verified }
}

function Get-SmtpMigrationBannerBackups {
    <#
    .SYNOPSIS
        The backups of the notice rule under a reports folder, newest first (read-only).
    #>
    param([string]$Root)
    if (-not $Root -or -not (Test-Path -LiteralPath $Root)) { return }
    $found = @(Get-ChildItem -LiteralPath $Root -Directory -Filter 'Banner-*' -ErrorAction SilentlyContinue | Sort-Object Name -Descending)
    foreach ($d in $found) {
        $path = Join-Path $d.FullName 'Banner-Backup.json'
        if (-not (Test-Path -LiteralPath $path)) { continue }
        try { $doc = [System.IO.File]::ReadAllText($path) | ConvertFrom-Json } catch { continue }
        if ([string](Get-MigProp $doc 'Kind') -ne 'BannerRule') { continue }
        [pscustomobject]@{ Path = $path; Time = [string](Get-MigProp $doc 'Time'); Action = [string](Get-MigProp $doc 'Action'); Undone = [string](Get-MigProp $doc 'Undone') }
    }
}

function Restore-SmtpMigrationBannerRule {
    <#
    .SYNOPSIS
        Undoes one change to the notice rule from its backup: removes a rule that was created,
        puts back the earlier settings after an update, or re-creates a rule that was removed.
        Needs the word ROLLBACK, and refuses when the rule is no longer as that change left it.
    #>
    param([Parameter(Mandatory = $true)][string]$BackupPath, [Parameter(Mandatory = $true)][string]$Confirmation)
    if ($Confirmation -cne 'ROLLBACK') { throw 'The undo was not confirmed. Nothing was changed.' }
    Assert-MigBannerConnected
    if (-not (Test-Path -LiteralPath $BackupPath)) { throw "The backup was not found: $BackupPath" }
    $doc = [System.IO.File]::ReadAllText($BackupPath) | ConvertFrom-Json
    if ([string](Get-MigProp $doc 'Kind') -ne 'BannerRule') { throw 'This file is not a backup of the notice rule.' }
    if ([string](Get-MigProp $doc 'Undone')) { throw "This change was already undone on $([string]$doc.Undone)." }
    $before = Read-MigBannerSettings (Get-MigProp $doc 'Before')
    $after = Read-MigBannerSettings (Get-MigProp $doc 'After')
    $now = ConvertTo-MigBannerSnapshot (Invoke-MigBannerCommand -Verb Get)
    if ($null -ne $now -and -not ([string]$now.Comments).StartsWith($script:BannerComment)) { throw "The mail flow rule named '$($script:BannerRuleName)' was not created by this app. It was left alone." }
    # Re-check: the rule must still be as that change left it.
    if (-not (Test-MigBannerMatches $after)) { throw 'The rule in Exchange Online is no longer as this change left it, so it was not touched. Look at the rule first.' }
    if ($null -eq $before) { Invoke-MigBannerCommand -Verb Remove }
    elseif ($null -eq $now) { Invoke-MigBannerCommand -Verb New -Settings $before }
    else { Invoke-MigBannerCommand -Verb Set -Settings $before }
    $verified = Test-MigBannerMatches $before
    if ($verified) {
        $doc | Add-Member -NotePropertyName Undone -NotePropertyValue (Get-Date).ToString('s') -Force
        [System.IO.File]::WriteAllText($BackupPath, ($doc | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding($false)))
    }
    return [pscustomobject]@{ Status = $(if ($verified) { 'OK' } else { 'WARN' }); Result = $(if ($null -eq $before) { 'REMOVED' } else { 'RESTORED' }); BackupPath = $BackupPath; Verified = $verified }
}
