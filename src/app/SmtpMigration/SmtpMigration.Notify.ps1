# Sending the user notices through Microsoft 365 (Microsoft Graph sendMail, delegated sign-in).
# No password, secret or token is stored by this tool: the sign-in is Microsoft's own window and
# the session ends with the app. Needs Windows PowerShell 5.1 and the Microsoft.Graph.Authentication
# module. In the demo directory nothing is ever sent: messages go to an in-memory list.

$script:MailSender = $null      # @{ Account; Fake }
$script:MailSendHook = $null    # tests: a script block called instead of Graph (param $Uri, $Payload)
$script:MailWaitSeconds = 30    # pause after a "too many requests" answer

function Get-SmtpMigrationMailSender {
    <#
    .SYNOPSIS
        Whether notices can be sent from here: module present, signed in, and as whom.
    #>
    $module = $false
    if ($script:Fake) { $module = $true }
    else { try { $module = [bool](Get-Module -ListAvailable -Name Microsoft.Graph.Authentication | Select-Object -First 1) } catch { } }
    $connected = ($null -ne $script:MailSender)
    if ($connected -and $script:MailSender.Fake -and -not $script:Fake) { $script:MailSender = $null; $connected = $false }
    [pscustomobject]@{
        ModuleInstalled = $module
        Connected       = $connected
        Account         = $(if ($connected) { [string]$script:MailSender.Account } else { '' })
        Demo            = [bool]$script:Fake
    }
}

function Install-SmtpMigrationMailModule {
    <#
    .SYNOPSIS
        Installs Microsoft's Microsoft.Graph.Authentication module for the current user.
    #>
    if ($PSVersionTable.PSVersion -lt [version]'5.1') {
        throw 'PowerShell 5.1 is required first. Install Windows Management Framework 5.1, restart, and try again.'
    }
    try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }
    if (-not (Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue)) {
        Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force -ErrorAction Stop | Out-Null
    }
    Install-Module -Name Microsoft.Graph.Authentication -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
}

function Connect-SmtpMigrationMailSender {
    <#
    .SYNOPSIS
        Signs in to Microsoft 365 for sending mail (permission: send mail as you, and from
        mailboxes you may send as). In the demo directory it only pretends.
    #>
    if ($script:Fake) {
        $script:MailSender = @{ Account = 'admin@new.example.gov'; Fake = $true }
        if (-not $script:Fake.ContainsKey('SentMail')) { $script:Fake.SentMail = New-Object System.Collections.Generic.List[object] }
        return (Get-SmtpMigrationMailSender)
    }
    if ($PSVersionTable.PSVersion -lt [version]'5.1') { throw 'Sending through Microsoft 365 needs Windows PowerShell 5.1 or later. Use Outlook drafts or the .eml files instead.' }
    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication | Select-Object -First 1)) {
        throw "Microsoft's Microsoft.Graph.Authentication module is not installed. Click 'Install module' first, or use Outlook drafts or the .eml files instead."
    }
    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
    $connect = @{ Scopes = @('Mail.Send', 'Mail.Send.Shared', 'User.Read'); ErrorAction = 'Stop' }
    if ((Get-Command Connect-MgGraph).Parameters.ContainsKey('NoWelcome')) { $connect.NoWelcome = $true }
    Connect-MgGraph @connect | Out-Null
    $context = Get-MgContext
    if ($null -eq $context -or -not $context.Account) { throw 'The Microsoft 365 sign-in did not complete.' }
    $script:MailSender = @{ Account = [string]$context.Account; Fake = $false }
    return (Get-SmtpMigrationMailSender)
}

function Disconnect-SmtpMigrationMailSender {
    if ($script:MailSender -and -not $script:MailSender.Fake) { try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch { } }
    $script:MailSender = $null
}

function Get-SmtpMigrationFakeSentMail {
    # Demo and tests: the messages that would have been sent.
    if ($script:Fake -and $script:Fake.ContainsKey('SentMail')) { return $script:Fake.SentMail.ToArray() }
}

function Send-MigMailMessage {
    # One message. Throws on failure; waits and retries when Microsoft 365 says "slow down".
    # -Html sends the designed notice; Microsoft 365 adds the plain-text version itself.
    param([string]$From, [string[]]$To, [string]$Subject, [string]$Body, [string]$Html, [scriptblock]$OnIdle, $Logo)
    $recipients = @($To | Where-Object { $_ } | ForEach-Object { @{ emailAddress = @{ address = [string]$_ } } })
    if ($recipients.Count -eq 0) { throw 'There is no address to send to.' }
    $payload = @{
        message         = @{ subject = $Subject; body = $(if ($Html) { @{ contentType = 'HTML'; content = $Html } } else { @{ contentType = 'Text'; content = $Body } }); toRecipients = $recipients }
        saveToSentItems = $true
    }
    if ($Html -and $Logo) {
        # The logo goes inside the message as an inline picture; the HTML refers to it by its id.
        $payload.message.attachments = @(@{ '@odata.type' = '#microsoft.graph.fileAttachment'; name = 'logo.png'; contentType = 'image/png'; contentBytes = [string]$Logo.Base64; contentId = [string]$Logo.ContentId; isInline = $true })
    }
    $uri = 'https://graph.microsoft.com/v1.0/me/sendMail'
    if ($From) { $uri = 'https://graph.microsoft.com/v1.0/users/{0}/sendMail' -f [uri]::EscapeDataString($From) }

    if ($script:Fake) {
        # The demo directory never sends anything.
        if (-not $script:Fake.ContainsKey('SentMail')) { $script:Fake.SentMail = New-Object System.Collections.Generic.List[object] }
        $failKey = "mail|$($To[0])"
        if ($script:Fake.FailOn.ContainsKey($failKey)) { $script:Fake.FailOn.Remove($failKey); throw 'Simulated send failure.' }
        $script:Fake.SentMail.Add([pscustomobject]@{ From = $From; To = ($To -join '; '); Subject = $Subject; Body = $Body; Html = $Html; Logo = [bool]($Html -and $Logo) })
        return
    }
    for ($attempt = 1; ; $attempt++) {
        try {
            if ($script:MailSendHook) { & $script:MailSendHook $uri $payload }
            else { Invoke-MgGraphRequest -Method POST -Uri $uri -Body ($payload | ConvertTo-Json -Depth 8) -ContentType 'application/json' -ErrorAction Stop | Out-Null }
            return
        }
        catch {
            $text = [string]$_.Exception.Message
            $busy = ($text -match '429|TooManyRequests|ApplicationThrottled|throttl|503|ServiceUnavailable')
            if (-not $busy -or $attempt -ge 4) { throw }
            Wait-MigMail -Milliseconds ($script:MailWaitSeconds * 1000 * $attempt) -OnIdle $OnIdle
        }
    }
}

function Wait-MigMail {
    # Waits in short slices so a window can stay responsive (and a Stop click is seen).
    param([int]$Milliseconds, [scriptblock]$OnIdle)
    $until = [DateTime]::UtcNow.AddMilliseconds($Milliseconds)
    while ([DateTime]::UtcNow -lt $until) {
        if ($OnIdle) { & $OnIdle }
        Start-Sleep -Milliseconds 100
    }
}

function Get-MigNoticeRecipients {
    param($Person, [string]$SendTo)
    $old = [string]$Person.CurrentAddress; $new = [string]$Person.NewAddress
    if ($SendTo -eq 'New') { return @($new) }
    if ($SendTo -eq 'Both' -and $new -and $new -ne $old) { return @($old, $new) }
    return @($old)
}

function Get-SmtpMigrationNoticeSendLog {
    <#
    .SYNOPSIS
        The rows of a send log (empty when there is none yet).
    #>
    param([string]$LogPath)
    if (-not $LogPath -or -not (Test-Path -LiteralPath $LogPath)) { return }
    try { return @(Import-Csv -LiteralPath $LogPath) } catch { return }
}

function Send-SmtpMigrationNoticeTest {
    <#
    .SYNOPSIS
        Sends one notice, filled in for the first person of the run, to an address you choose
        (normally your own) so you can see exactly what people will get.
    #>
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Rows,
        [Parameter(Mandatory = $true)][string]$TestTo,
        [string]$From, [string]$ChangeDate, [string]$Organization, [string]$Contact
    )
    if ($null -eq $script:MailSender) { throw 'Sign in to Microsoft 365 first.' }
    if ($TestTo -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { throw "'$TestTo' is not an email address." }
    $person = @(Get-SmtpMigrationUserNoticeList -Rows $Rows -ChangeDate $ChangeDate) | Select-Object -First 1
    if ($null -eq $person) { throw 'No account is marked to change, so there is no notice to test.' }
    $n = Get-SmtpMigrationUserNoticeText -Person $person -ChangeDate $ChangeDate -Organization $Organization -Contact $Contact
    $testLine = "This is a test. The real notice goes to $($n.To)."
    $testHtml = ([string]$n.Html).Replace('<!--TEST-->', '<p style="margin:0 0 14px 0;padding:8px 12px;background-color:#fff4d6;border:1px solid #e0b84a;font-size:13px;line-height:18px;color:#5c4400;">' + (ConvertTo-MigHtmlText $testLine) + '</p>')
    Send-MigMailMessage -From $From -To @($TestTo) -Subject "[TEST] $($n.Subject)" -Body ("$testLine`r`n`r`n" + $n.Body) -Html $testHtml -Logo $n.Logo
    return [pscustomobject]@{ Result = $(if ($script:Fake) { 'DEMO' } else { 'SENT' }); To = $TestTo; For = $person.Name }
}

function Send-SmtpMigrationUserNotices {
    <#
    .SYNOPSIS
        Sends each person their filled-in notice through Microsoft 365, paced to stay inside
        Exchange Online's sending limits, with a log that makes the run safe to stop and resume.
    .PARAMETER Confirmation
        Must be exactly SEND.
    .PARAMETER SendTo
        Old (the current address; default), New, or Both.
    .PARAMETER LogPath
        CSV send log. People already logged as sent are skipped, so a second run only sends
        what is left (and retries the failures).
    .PARAMETER DelayMilliseconds
        Pause between messages. The default keeps to under 30 messages a minute.
    .PARAMETER ShouldStop
        Script block; when it returns $true the run stops before the next message.
    .OUTPUTS
        One row per person: Status, Result (SENT, DEMO, FAILED, ALREADY SENT, NOT SENT), Name, To, Error, Time.
    #>
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Rows,
        [Parameter(Mandatory = $true)][string]$Confirmation,
        [Parameter(Mandatory = $true)][string]$LogPath,
        [ValidateSet('Old', 'New', 'Both')][string]$SendTo = 'Old',
        [string]$From, [string]$ChangeDate, [string]$Organization, [string]$Contact,
        [int]$DelayMilliseconds = 2100,
        [int]$MaxCount = 0,
        [scriptblock]$OnProgress, [scriptblock]$OnIdle, [scriptblock]$ShouldStop
    )
    if ($Confirmation -cne 'SEND') { throw 'Sending was not confirmed. Nothing was sent.' }
    if ($null -eq $script:MailSender) { throw 'Sign in to Microsoft 365 first.' }

    $list = @(Get-SmtpMigrationUserNoticeList -Rows $Rows -ChangeDate $ChangeDate)
    $done = @{}
    foreach ($r in @(Get-SmtpMigrationNoticeSendLog -LogPath $LogPath)) {
        if ($r -and @('SENT', 'DEMO') -contains [string]$r.Result) { $done[([string]$r.To).ToLowerInvariant()] = $true }
    }
    $folder = Split-Path -Parent $LogPath
    if ($folder -and -not (Test-Path -LiteralPath $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }

    $index = 0; $sentNow = 0; $stopped = $false
    foreach ($person in $list) {
        $index++
        $to = @(Get-MigNoticeRecipients -Person $person -SendTo $SendTo)
        $toText = $to -join '; '
        $row = [pscustomobject]@{ Status = 'OK'; Result = ''; Name = $person.Name; To = $toText; Error = ''; Time = (Get-Date).ToString('s') }
        if ($done.ContainsKey($toText.ToLowerInvariant())) { $row.Result = 'ALREADY SENT'; $row; continue }
        if (-not $stopped -and $ShouldStop -and (& $ShouldStop)) { $stopped = $true }
        if (-not $stopped -and $MaxCount -gt 0 -and $sentNow -ge $MaxCount) { $stopped = $true }
        if ($stopped) { $row.Status = 'WARN'; $row.Result = 'NOT SENT'; $row.Error = 'The run was stopped before this one. Send again to continue.'; $row; continue }

        if ($OnProgress) { & $OnProgress $index $list.Count "Sending to $toText" }
        if ($sentNow -gt 0 -and $DelayMilliseconds -gt 0 -and -not $script:Fake) { Wait-MigMail -Milliseconds $DelayMilliseconds -OnIdle $OnIdle }
        $n = Get-SmtpMigrationUserNoticeText -Person $person -ChangeDate $ChangeDate -Organization $Organization -Contact $Contact
        try {
            Send-MigMailMessage -From $From -To $to -Subject $n.Subject -Body $n.Body -Html $n.Html -OnIdle $OnIdle -Logo $n.Logo
            $row.Result = $(if ($script:Fake) { 'DEMO' } else { 'SENT' })
            $done[$toText.ToLowerInvariant()] = $true
        }
        catch { $row.Status = 'ERROR'; $row.Result = 'FAILED'; $row.Error = $_.Exception.Message }
        $sentNow++
        # Logged straight away, so a crash or a closed window never loses what was sent.
        $row | Select-Object Time, Result, Name, To, Error | Export-Csv -LiteralPath $LogPath -NoTypeInformation -Encoding UTF8 -Append
        $row
        if ($OnIdle) { & $OnIdle }
    }
}


function Send-SmtpMigrationAnnouncementTest {
    <#
    .SYNOPSIS
        Sends the announcement once, marked as a test, to an address you choose (normally your own).
    #>
    param(
        [Parameter(Mandatory = $true)]$Announcement,
        [Parameter(Mandatory = $true)][string]$TestTo,
        [string]$From, [int]$RecipientCount = 0
    )
    if ($null -eq $script:MailSender) { throw 'Sign in to Microsoft 365 first.' }
    if ($TestTo -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { throw "'$TestTo' is not an email address." }
    $testLine = "This is a test. The real announcement goes to $RecipientCount recipient(s), one message each."
    $testHtml = ([string]$Announcement.Html).Replace('<!--TEST-->', '<p style="margin:0 0 14px 0;padding:8px 12px;background-color:#fff4d6;border:1px solid #e0b84a;font-size:13px;line-height:18px;color:#5c4400;">' + (ConvertTo-MigHtmlText $testLine) + '</p>')
    Send-MigMailMessage -From $From -To @($TestTo) -Subject "[TEST] $($Announcement.Subject)" -Body ("$testLine`r`n`r`n" + $Announcement.Body) -Html $testHtml -Logo $Announcement.Logo
    return [pscustomobject]@{ Result = $(if ($script:Fake) { 'DEMO' } else { 'SENT' }); To = $TestTo; For = 'everyone' }
}

function Send-SmtpMigrationAnnouncement {
    <#
    .SYNOPSIS
        Sends the general announcement to a list of addresses through Microsoft 365: one message
        per recipient, so nobody sees who else got it, paced and logged like the user notices
        and just as safe to stop and resume.
    .PARAMETER Confirmation
        Must be exactly SEND.
    .OUTPUTS
        One row per recipient: Status, Result (SENT, DEMO, FAILED, ALREADY SENT, NOT SENT), Name, To, Error, Time.
    #>
    param(
        [Parameter(Mandatory = $true)]$Announcement,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$Recipients,
        [Parameter(Mandatory = $true)][string]$Confirmation,
        [Parameter(Mandatory = $true)][string]$LogPath,
        [string]$From,
        [int]$DelayMilliseconds = 2100,
        [int]$MaxCount = 0,
        [scriptblock]$OnProgress, [scriptblock]$OnIdle, [scriptblock]$ShouldStop
    )
    if ($Confirmation -cne 'SEND') { throw 'Sending was not confirmed. Nothing was sent.' }
    if ($null -eq $script:MailSender) { throw 'Sign in to Microsoft 365 first.' }

    $list = @((ConvertTo-SmtpMigrationAddressList -Text $Recipients).Valid)
    $done = @{}
    foreach ($r in @(Get-SmtpMigrationNoticeSendLog -LogPath $LogPath)) {
        if ($r -and @('SENT', 'DEMO') -contains [string]$r.Result) { $done[([string]$r.To).ToLowerInvariant()] = $true }
    }
    $folder = Split-Path -Parent $LogPath
    if ($folder -and -not (Test-Path -LiteralPath $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }

    $index = 0; $sentNow = 0; $stopped = $false
    foreach ($to in $list) {
        $index++
        $row = [pscustomobject]@{ Status = 'OK'; Result = ''; Name = $to; To = $to; Error = ''; Time = (Get-Date).ToString('s') }
        if ($done.ContainsKey($to.ToLowerInvariant())) { $row.Result = 'ALREADY SENT'; $row; continue }
        if (-not $stopped -and $ShouldStop -and (& $ShouldStop)) { $stopped = $true }
        if (-not $stopped -and $MaxCount -gt 0 -and $sentNow -ge $MaxCount) { $stopped = $true }
        if ($stopped) { $row.Status = 'WARN'; $row.Result = 'NOT SENT'; $row.Error = 'The run was stopped before this one. Send again to continue.'; $row; continue }

        if ($OnProgress) { & $OnProgress $index $list.Count "Sending to $to" }
        if ($sentNow -gt 0 -and $DelayMilliseconds -gt 0 -and -not $script:Fake) { Wait-MigMail -Milliseconds $DelayMilliseconds -OnIdle $OnIdle }
        try {
            Send-MigMailMessage -From $From -To @($to) -Subject $Announcement.Subject -Body $Announcement.Body -Html $Announcement.Html -OnIdle $OnIdle -Logo $Announcement.Logo
            $row.Result = $(if ($script:Fake) { 'DEMO' } else { 'SENT' })
            $done[$to.ToLowerInvariant()] = $true
        }
        catch { $row.Status = 'ERROR'; $row.Result = 'FAILED'; $row.Error = $_.Exception.Message }
        $sentNow++
        $row | Select-Object Time, Result, Name, To, Error | Export-Csv -LiteralPath $LogPath -NoTypeInformation -Encoding UTF8 -Append
        $row
        if ($OnIdle) { & $OnIdle }
    }
}


function Format-SmtpMigrationTimeLeft {
    <#
    .SYNOPSIS
        "about 12 minutes left" for a long job, from how many items are done, how many there are
        and how long it has taken so far. Empty until there is something to go on.
    #>
    param([int]$Done, [int]$Total, [double]$ElapsedSeconds)
    if ($Total -le 0 -or $Done -le 0 -or $Done -ge $Total -or $ElapsedSeconds -le 0) { return '' }
    $left = ($ElapsedSeconds / $Done) * ($Total - $Done)
    if ($left -lt 50) { return 'less than a minute left' }
    $minutes = [int][Math]::Ceiling($left / 60.0)
    if ($minutes -lt 60) { return "about $minutes minute$(if ($minutes -ne 1) { 's' }) left" }
    $hours = [int][Math]::Floor($minutes / 60); $rest = $minutes - ($hours * 60)
    return "about $hours hour$(if ($hours -ne 1) { 's' })$(if ($rest) { " $rest min" }) left"
}
