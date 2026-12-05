#Requires -Version 3.0
<#
    SmtpMigration engine module.

    Moves user and group primary SMTP addresses from one domain to another, for
    any Exchange / Microsoft 365 domain change:
      * on-premises Active Directory objects (including objects synced to
        Microsoft 365 by Entra Connect), over plain LDAP - no RSAT needed
      * cloud-only Exchange Online mailboxes and groups

    Shared by the GUI (Start-SmtpMigrationGui.ps1) and the command line
    (Start-SmtpMigration.ps1). Directory access lives in SmtpMigration.Directories.ps1.

    Compatible with Windows PowerShell 3.0 and later (Windows Server 2012+).

    Conventions:
      * Functions emit results element by element and callers wrap calls in @(...).
        No function uses "return ,$x", because @(FunctionThatReturnsCommaArray)
        produces a NESTED array.
      * Every AD read and write in one run goes to the same domain controller.
      * Objects are re-read by ObjectGUID, never by DN.
#>

Set-StrictMode -Version 2.0

$script:SupportedColumns = @('Username', 'LogonName', 'SamAccountName', 'GroupName', 'EmailAddress')
$script:NewAddressColumns = @('NewEmailAddress', 'NewEmail', 'NewPrimarySMTP')

# =============================================================================
# Small generic helpers
# =============================================================================

function Get-MigProp {
    # StrictMode-safe property read. Returns $null when the property is absent
    # (for example UserPrincipalName on a group).
    param($InputObject, [string]$Name)

    if ($null -eq $InputObject) { return $null }
    $property = $InputObject.PSObject.Properties[$Name]
    if ($null -eq $property) { return $null }
    return $property.Value
}

function Get-MigString {
    param($InputObject, [string]$Name)

    $value = Get-MigProp -InputObject $InputObject -Name $Name
    if ($null -eq $value) { return '' }
    return [string]$value
}

function Get-MigProxyList {
    # Emits each non-empty proxy address as a string.
    param($AdObject)

    $value = Get-MigProp -InputObject $AdObject -Name 'proxyAddresses'
    if ($null -eq $value) { return }

    foreach ($address in @($value)) {
        $text = [string]$address
        if (-not [string]::IsNullOrWhiteSpace($text)) { $text }
    }
}

function Invoke-MigProgress {
    param([scriptblock]$Callback, [int]$Index, [int]$Total, [string]$Text)

    # Whatever the callback writes must never become part of a function's result.
    # A failing callback (for example a UI repaint error) must never stop a run half-way.
    if ($Callback) { try { $null = & $Callback $Index $Total $Text } catch { } }
}

function ConvertTo-SmtpMigrationDomain {
    <#
    .SYNOPSIS
        Normalizes and validates a domain typed by a person ("@Contoso.com " -> "contoso.com").
    #>
    [CmdletBinding()]
    param([AllowEmptyString()][AllowNull()][string]$Domain)

    if ([string]::IsNullOrWhiteSpace($Domain)) {
        throw 'A domain name is required.'
    }

    $normalized = $Domain.Trim().TrimStart('@').TrimEnd('.')
    $pattern = '^(?=.{1,253}$)(?:[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?\.)+[A-Za-z](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])$'

    if ($normalized -notmatch $pattern) {
        throw "'$Domain' is not a valid domain name (example: contoso.com)."
    }

    return $normalized.ToLowerInvariant()
}

function Split-MigAddress {
    # Returns @{Local; Domain} or $null for anything that is not local@domain.
    param([AllowEmptyString()][AllowNull()][string]$Address)

    if ([string]::IsNullOrWhiteSpace($Address)) { return $null }

    $at = $Address.LastIndexOf('@')
    if ($at -lt 1 -or $at -eq ($Address.Length - 1)) { return $null }

    return [pscustomobject]@{
        Local  = $Address.Substring(0, $at)
        Domain = $Address.Substring($at + 1)
    }
}

# =============================================================================
# Pure address logic (no AD access; fully unit-tested)
# =============================================================================

function Get-MigPrimarySmtp {
    # Emits every proxy that is an uppercase SMTP: primary (should be exactly one).
    param([AllowEmptyCollection()][string[]]$ProxyAddresses)

    foreach ($address in @($ProxyAddresses)) {
        if ($address -cmatch '^SMTP:') { $address }
    }
}

function Get-MigDomainAddresses {
    # Emits each SMTP address (without prefix) on the given domain, de-duplicated case-insensitively.
    param(
        [AllowEmptyCollection()][string[]]$ProxyAddresses,
        [Parameter(Mandatory = $true)][string]$Domain
    )

    $seen = @{}
    foreach ($address in @($ProxyAddresses)) {
        if ([string]::IsNullOrWhiteSpace($address) -or $address -inotmatch '^smtp:') { continue }

        $email = $address.Substring(5)
        $parts = Split-MigAddress -Address $email
        if ($null -eq $parts -or $parts.Domain -ine $Domain) { continue }

        $key = $email.ToLowerInvariant()
        if (-not $seen.ContainsKey($key)) {
            $seen[$key] = $true
            $email
        }
    }
}

function Get-MigNewDomainAddresses {
    # Emits every new-domain address this object should end up with: one per
    # old-domain alias (same local part) plus the new primary.
    param(
        [AllowEmptyCollection()][string[]]$ProxyAddresses,
        [Parameter(Mandatory = $true)][string]$OldDomain,
        [Parameter(Mandatory = $true)][string]$NewDomain,
        [Parameter(Mandatory = $true)][string]$NewPrimary
    )

    $seen = @{}
    foreach ($oldAddress in @(Get-MigDomainAddresses -ProxyAddresses $ProxyAddresses -Domain $OldDomain)) {
        $parts = Split-MigAddress -Address $oldAddress
        $target = "$($parts.Local)@$NewDomain"
        $key = $target.ToLowerInvariant()
        if (-not $seen.ContainsKey($key)) {
            $seen[$key] = $true
            $target
        }
    }

    if (-not $seen.ContainsKey($NewPrimary.ToLowerInvariant())) {
        $NewPrimary
    }
}

function New-MigProxyAddressSet {
    <#
    .SYNOPSIS
        Builds the complete new proxyAddresses value.
    .DESCRIPTION
        * Non-SMTP proxies (X500, SIP, EUM, ...) are kept exactly as they are.
        * Every existing SMTP address is kept, as a lowercase smtp: alias.
        * Every old-domain address gains a matching new-domain alias.
        * The new primary is added exactly once as uppercase SMTP:.
    #>
    param(
        [AllowEmptyCollection()][string[]]$ProxyAddresses,
        [Parameter(Mandatory = $true)][string]$OldPrimary,
        [Parameter(Mandatory = $true)][string]$NewPrimary,
        [Parameter(Mandatory = $true)][string]$OldDomain,
        [Parameter(Mandatory = $true)][string]$NewDomain
    )

    $result = New-Object System.Collections.Generic.List[string]
    $seen = @{}

    $addAlias = {
        param([string]$Email)
        if ($Email -ieq $NewPrimary) { return }
        $key = $Email.ToLowerInvariant()
        if (-not $seen.ContainsKey($key)) {
            $seen[$key] = $true
            $result.Add("smtp:$Email")
        }
    }

    foreach ($address in @($ProxyAddresses)) {
        if ([string]::IsNullOrWhiteSpace($address)) { continue }

        if ($address -inotmatch '^smtp:') {
            $result.Add($address)
            continue
        }

        $email = $address.Substring(5)
        & $addAlias $email

        $parts = Split-MigAddress -Address $email
        if ($null -ne $parts -and $parts.Domain -ieq $OldDomain) {
            & $addAlias "$($parts.Local)@$NewDomain"
        }
    }

    & $addAlias $OldPrimary
    $result.Add("SMTP:$NewPrimary")

    foreach ($entry in $result) { $entry }
}

function Get-MigProposedUpn {
    param(
        [AllowEmptyString()][string]$CurrentUpn,
        [Parameter(Mandatory = $true)][string]$NewPrimary,
        [Parameter(Mandatory = $true)][string]$NewDomain,
        [ValidateSet('SmtpPrefix', 'KeepUpnPrefix')][string]$Mode = 'SmtpPrefix'
    )

    if ($Mode -eq 'KeepUpnPrefix') {
        $parts = Split-MigAddress -Address $CurrentUpn
        if ($null -eq $parts) { return $null }
        return "$($parts.Local)@$NewDomain"
    }

    $parts = Split-MigAddress -Address $NewPrimary
    return "$($parts.Local)@$NewDomain"
}

. (Join-Path $PSScriptRoot 'SmtpMigration.Directories.ps1')
. (Join-Path $PSScriptRoot 'SmtpMigration.Reports.ps1')
. (Join-Path $PSScriptRoot 'SmtpMigration.Domains.ps1')
. (Join-Path $PSScriptRoot 'SmtpMigration.Guidance.ps1')
. (Join-Path $PSScriptRoot 'SmtpMigration.Fixes.ps1')
. (Join-Path $PSScriptRoot 'SmtpMigration.Notify.ps1')
. (Join-Path $PSScriptRoot 'SmtpMigration.Batches.ps1')
. (Join-Path $PSScriptRoot 'SmtpMigration.Banner.ps1')
. (Join-Path $PSScriptRoot 'SmtpMigration.Workbook.ps1')
. (Join-Path $PSScriptRoot 'SmtpMigration.Export.ps1')

# =============================================================================
# Input
# =============================================================================

function Import-SmtpMigrationTargets {
    <#
    .SYNOPSIS
        Reads targets from a CSV (Username, LogonName, GroupName, EmailAddress columns) or from a list of identifiers.
    .DESCRIPTION
        In a list, any entry containing "@" is treated as an email address and anything
        else as a user or group name. Blank lines and lines starting with # are ignored.
    #>
    [CmdletBinding(DefaultParameterSetName = 'Csv')]
    param(
        [Parameter(Mandatory = $true, ParameterSetName = 'Csv')][string]$CsvPath,
        [Parameter(Mandatory = $true, ParameterSetName = 'List')][AllowEmptyCollection()][AllowEmptyString()][string[]]$Identity
    )

    if ($PSCmdlet.ParameterSetName -eq 'Csv') {
        if ([string]::IsNullOrWhiteSpace($CsvPath) -or -not (Test-Path -LiteralPath $CsvPath -PathType Leaf)) {
            throw "The CSV file '$CsvPath' does not exist."
        }

        if ([System.IO.Path]::GetExtension($CsvPath) -ieq '.xlsx') {
            throw "'$(Split-Path -Leaf $CsvPath)' is an Excel workbook. Import it first (Browse... in the app, or Import-SmtpMigrationReviewWorkbook), then check one of the lists it writes."
        }
        $rows = @(Import-Csv -LiteralPath $CsvPath)
        if ($rows.Count -eq 0) { return }

        $headers = @($rows[0].PSObject.Properties | ForEach-Object { $_.Name })
        $supported = @($script:SupportedColumns | Where-Object { $headers -contains $_ })
        if ($supported.Count -eq 0) {
            throw "The CSV must contain at least one of these columns: $($script:SupportedColumns -join ', '). Found: $($headers -join ', ')."
        }

        foreach ($row in $rows) {
            $hasValue = $false
            foreach ($column in $supported) {
                if (-not [string]::IsNullOrWhiteSpace((Get-MigString $row $column))) { $hasValue = $true }
            }
            if ($hasValue) { $row }
        }
        return
    }

    foreach ($chunk in @($Identity)) {
        if ($null -eq $chunk) { continue }
        foreach ($line in ($chunk -split '[\r\n]+')) {
            $item = $line.Trim()
            if (-not $item -or $item.StartsWith('#')) { continue }

            if ($item.Contains('@')) {
                [pscustomobject]@{ EmailAddress = $item }
            }
            else {
                [pscustomobject]@{ Username = $item; GroupName = $item }
            }
        }
    }
}

function Get-MigRowIdentifier {
    param($Row)

    foreach ($column in @('Username', 'LogonName', 'SamAccountName', 'EmailAddress', 'GroupName')) {
        $v = (Get-MigString $Row $column).Trim()
        if ($v) { return $v }
    }
    return '(blank row)'
}

function Get-MigRowNewAddress {
    # Explicit per-person new address, if the input row has one:
    #   NewEmailAddress / NewEmail / NewPrimarySMTP column, or the classic
    #   "SamAccountName,Email" mapping format (Email = the NEW address).
    param($Row)

    foreach ($column in $script:NewAddressColumns) {
        $v = (Get-MigString $Row $column).Trim()
        if ($v) { return $v }
    }
    if ($Row.PSObject.Properties['SamAccountName'] -and $Row.PSObject.Properties['Email'] -and -not $Row.PSObject.Properties['EmailAddress']) {
        $v = (Get-MigString $Row 'Email').Trim()
        if ($v) { return $v }
    }
    return ''
}

# =============================================================================
# Resolution
# =============================================================================

function Resolve-SmtpMigrationTarget {
    <#
    .SYNOPSIS
        Finds the single user or group an input row refers to.
    .DESCRIPTION
        AD lookup order (first unique hit wins, first ambiguous hit stops):
          Username     -> user sAMAccountName, user Name, user UPN prefix
          LogonName    -> user sAMAccountName
          EmailAddress -> user mail, group mail, then any user/group holding it as a proxy address
          GroupName    -> group sAMAccountName, group Name
        Exchange Online: EmailAddress -> any recipient holding the address;
          names -> Alias, Name or DisplayName.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Row,
        [ValidateSet('AD', 'EXO')][string]$Directory = 'AD',
        [string]$UpnLookupSuffix
    )

    $steps = New-Object System.Collections.Generic.List[object]
    $addStep = {
        param($Kind, $By, $Value, $Label)
        $steps.Add([pscustomobject]@{ Kind = $Kind; By = $By; Value = $Value; Label = $Label })
    }

    $username = (Get-MigString $Row 'Username').Trim()
    $logon = (Get-MigString $Row 'LogonName').Trim()
    if (-not $logon) { $logon = (Get-MigString $Row 'SamAccountName').Trim() }
    $email = (Get-MigString $Row 'EmailAddress').Trim()
    $group = (Get-MigString $Row 'GroupName').Trim()

    if ($Directory -eq 'EXO') {
        if ($email) { & $addStep 'Cloud' 'Address' $email "Exchange Online address '$email'" }
        $names = New-Object System.Collections.Generic.List[string]
        foreach ($n in @($username, $logon, $group)) { if ($n -and -not ($names -contains $n)) { $names.Add($n) } }
        foreach ($n in $names) { & $addStep 'Cloud' 'Name' $n "Exchange Online alias/name '$n'" }
    }
    else {
        if ($username) {
            & $addStep 'User' 'SamAccountName' $username "user sAMAccountName '$username'"
            & $addStep 'User' 'Name' $username "user Name '$username'"
            if ($UpnLookupSuffix -and -not $username.Contains('@')) {
                & $addStep 'User' 'UserPrincipalName' "$username@$UpnLookupSuffix" "user UPN '$username@$UpnLookupSuffix'"
            }
            if (-not $username.Contains('*')) {
                & $addStep 'User' 'UserPrincipalNamePrefix' $username "user UPN prefix '$username'"
            }
        }
        if ($logon -and $logon -ine $username) {
            & $addStep 'User' 'SamAccountName' $logon "user sAMAccountName (LogonName) '$logon'"
        }
        if ($email) {
            & $addStep 'User' 'mail' $email "user mail '$email'"
            & $addStep 'Group' 'mail' $email "group mail '$email'"
            & $addStep 'Proxy' '' $email "user/group proxy address '$email'"
        }
        if ($group) {
            & $addStep 'Group' 'SamAccountName' $group "group sAMAccountName '$group'"
            & $addStep 'Group' 'Name' $group "group Name '$group'"
        }
    }

    $attempts = New-Object System.Collections.Generic.List[string]

    foreach ($step in $steps) {
        $attempts.Add($step.Label)
        $found = @()

        switch ($step.Kind) {
            'User' { $found = @(Find-MigUser -By $step.By -Value $step.Value) }
            'Group' { $found = @(Find-MigGroup -By $step.By -Value $step.Value) }
            'Cloud' { $found = @(Find-MigCloudRecipient -By $step.By -Value $step.Value) }
            'Proxy' {
                $found = @(Find-MigAddressOwner -Address $step.Value -Directory AD | Where-Object {
                        $class = Get-MigString $_ 'ObjectClass'
                        $class -eq 'user' -or $class -eq 'group'
                    })
            }
        }

        if ($found.Count -gt 1) {
            return [pscustomobject]@{ Status = 'Ambiguous'; Object = $null; IsGroup = $false; Reason = "More than one object matched $($step.Label)." }
        }

        if ($found.Count -eq 1) {
            $hit = $found[0]
            $isGroup = (Get-MigString $hit 'ObjectClass') -eq 'group'
            if ($step.Kind -eq 'Proxy') {
                $hit = Get-MigObject -ObjectGUID (Get-MigString $hit 'ObjectGUID') -Directory AD
            }
            return [pscustomobject]@{ Status = 'Found'; Object = $hit; IsGroup = $isGroup; Reason = '' }
        }
    }

    $where = $(if ($Directory -eq 'EXO') { 'Exchange Online' } else { 'Active Directory' })
    return [pscustomobject]@{
        Status  = 'NotFound'
        Object  = $null
        IsGroup = $false
        Reason  = "No matching user or group in $where. Tried: $($attempts -join '; ')."
    }
}

# =============================================================================
# Preflight
# =============================================================================

function New-MigPlanItem {
    param([hashtable]$Values)

    $o = [ordered]@{
        Directory            = ''
        InputIdentifier      = ''
        ObjectType           = ''
        Name                 = ''
        SamAccountName       = ''
        CurrentPrimarySMTP   = ''
        ProposedPrimarySMTP  = ''
        NewAliases           = ''
        CurrentMail          = ''
        ProposedMail         = ''
        CurrentUPN           = ''
        ProposedUPN          = ''
        CurrentTargetAddress  = ''
        ProposedTargetAddress = ''
        Status               = ''
        Reason               = ''
        RecipientTypeDetails = ''
        TargetDomain         = ''
        ObjectGUID           = ''
        DistinguishedName    = ''
    }
    foreach ($key in $Values.Keys) { $o[$key] = $Values[$key] }
    return [pscustomobject]$o
}

function Get-MigConflicts {
    <#
        Emits a readable line for every other object already using one of the addresses.
        AD targets are also checked against cloud-only Exchange Online objects when
        Exchange Online is connected; EXO targets are also checked against AD when AD is connected.
    #>
    param(
        [AllowEmptyCollection()][string[]]$Addresses,
        [Parameter(Mandatory = $true)][string]$ExcludeObjectGUID,
        [ValidateSet('AD', 'EXO')][string]$Directory = 'AD'
    )

    foreach ($address in @($Addresses)) {
        foreach ($owner in @(Find-MigAddressOwner -Address $address -Directory $Directory)) {
            if ((Get-MigString $owner 'ObjectGUID') -eq $ExcludeObjectGUID) { continue }
            "$address is already used by $(Get-MigString $owner 'ObjectClass') '$(Get-MigString $owner 'Name')' ($(Get-MigString $owner 'DistinguishedName'))"
        }

        if ($Directory -eq 'AD' -and $script:Cloud.Connected) {
            foreach ($owner in @(Find-MigAddressOwner -Address $address -Directory EXO)) {
                if ([bool](Get-MigProp $owner 'IsDirSynced')) { continue }
                "$address is already used by cloud-only Exchange Online $(Get-MigString $owner 'RecipientTypeDetails') '$(Get-MigString $owner 'Name')'"
            }
        }

        if ($Directory -eq 'EXO' -and $script:Ad.Connected) {
            foreach ($owner in @(Find-MigAddressOwner -Address $address -Directory AD)) {
                "$address is already used in on-premises AD by $(Get-MigString $owner 'ObjectClass') '$(Get-MigString $owner 'Name')' ($(Get-MigString $owner 'DistinguishedName'))"
            }
        }
    }
}

function Get-MigRoutingAlias {
    # The alias Exchange uses for routing addresses: mailNickname, else the logon name.
    param($Object)
    $alias = (Get-MigString $Object 'mailNickname').Trim()
    if (-not $alias) { $alias = (Get-MigString $Object 'sAMAccountName').Trim() }
    return $alias
}

function Get-MigRoutingProposal {
    <#
        Pure decision logic for the hybrid routing changes (unit-tested).
        Returns @{ Status = 'READY' or 'SKIP'; Reason; Extra = plan fields }.
    #>
    param(
        [Parameter(Mandatory = $true)]$Object,
        [AllowEmptyCollection()][string[]]$Proxies,
        [bool]$IsGroup,
        [Parameter(Mandatory = $true)][string]$Change,
        [string]$RoutingDomain
    )

    $currentTarget = Get-MigString $Object 'targetAddress'
    $primaries = @(Get-MigPrimarySmtp -ProxyAddresses $Proxies)
    $currentPrimary = $(if ($primaries.Count -eq 1) { $primaries[0].Substring(5) } else { '' })
    $extra = @{ CurrentPrimarySMTP = $currentPrimary; ProposedPrimarySMTP = $currentPrimary; ProposedMail = (Get-MigString $Object 'mail'); CurrentTargetAddress = $currentTarget; ProposedTargetAddress = $currentTarget }
    $result = @{ Status = 'SKIP'; Reason = ''; Extra = $extra }
    $homeMdb = Get-MigString $Object 'HomeMDB'
    $moveStatus = Get-MigString $Object 'MoveStatus'

    if ($Change -eq 'ClearTargetAddress') {
        if ($IsGroup) { $result.Reason = 'Groups are not changed by this option.'; return $result }
        if (-not $currentTarget) { $result.Reason = 'There is no targetAddress to remove.'; return $result }
        if ($currentTarget -notmatch 'onmicrosoft\.com') { $result.Reason = "The targetAddress '$currentTarget' does not point to Microsoft 365, so it is left alone."; return $result }
        if (-not $homeMdb) { $result.Reason = 'This account has no on-premises mailbox (it lives in Microsoft 365). Removing its targetAddress would stop its mail being delivered.'; return $result }
        if ($moveStatus) { $result.Reason = "A mailbox move exists for this account (move status $moveStatus). Finish or remove the move request first."; return $result }
        $extra['ProposedTargetAddress'] = ''
        $result.Status = 'READY'
        return $result
    }

    if ($primaries.Count -ne 1) { $result.Reason = "Expected exactly one primary (uppercase SMTP:) address but found $($primaries.Count)."; return $result }

    $alias = Get-MigRoutingAlias -Object $Object
    if (-not $alias -or $alias -notmatch '^[A-Za-z0-9!#$%&''*+/=?^_`{|}~.-]+$') { $result.Reason = "The alias '$alias' cannot be used to build a routing address."; return $result }
    $routing = ("$alias@$RoutingDomain").ToLowerInvariant()
    $hasRouting = @($Proxies | Where-Object { $_ -imatch '^smtp:' -and $_.Substring(5) -ieq $routing }).Count -gt 0
    if (-not $hasRouting) { $extra['NewAliases'] = $routing }

    if ($Change -eq 'RoutingAddress') {
        if ($hasRouting) { $result.Reason = "Already has the routing address $routing."; return $result }
        $result.Status = 'READY'
        return $result
    }

    # TargetAddress
    if ($IsGroup) { $result.Reason = 'Groups do not use targetAddress. Use "Add the Microsoft 365 routing address" for groups.'; return $result }
    if ($homeMdb) { $result.Reason = 'This account still has an on-premises mailbox. Move the mailbox with a migration batch instead; Exchange then sets the routing for you.'; return $result }
    if ($moveStatus) { $result.Reason = "A mailbox move exists for this account (move status $moveStatus)."; return $result }
    $desired = "SMTP:$routing"
    if (($currentTarget -ieq $desired) -and $hasRouting) { $result.Reason = "Already routed to $routing."; return $result }
    if ($currentTarget -and $currentTarget -ine $desired -and $currentTarget -notmatch '(?i)@[^@]*\.onmicrosoft\.com$') {
        # For example a mail user forwarding to an outside mailbox: repointing it would lose that mail.
        $result.Reason = "The targetAddress '$currentTarget' points somewhere other than Microsoft 365, so it is left alone. Clear it by hand first if this account's mail really belongs in Microsoft 365."
        return $result
    }
    $extra['ProposedTargetAddress'] = $desired
    if ($currentTarget -and $currentTarget -ine $desired) { $result.Reason = "Note: replaces the current targetAddress '$currentTarget'." }
    $result.Status = 'READY'
    return $result
}

function Invoke-SmtpMigrationPreflight {
    <#
    .SYNOPSIS
        Works out exactly what would change for each target, without changing anything.
    .PARAMETER Directory
        AD (on-premises, synced objects) or EXO (cloud-only Exchange Online objects).
    .PARAMETER Change
        Smtp               - move primary addresses from -OldDomain to -NewDomain (old ones stay as aliases)
        UpnOnly            - change only the UPN suffix from -OldDomain to -NewDomain
        RoutingAddress     - AD hybrid: add the alias@<-RoutingDomain> address (e.g. contoso.mail.onmicrosoft.com)
        TargetAddress      - AD hybrid: point mail for accounts with no on-premises mailbox to Microsoft 365
                             (targetAddress = SMTP:alias@<-RoutingDomain>, and the routing address is added)
        ClearTargetAddress - AD hybrid repair: remove a *.onmicrosoft.com targetAddress from accounts that
                             still have an on-premises mailbox, so their mail is delivered on-premises again
    .PARAMETER NewLocalPart
        Current (default): the new address keeps the part before @ (jane.doe@old -> jane.doe@new).
        Username: the new address uses the logon name (AD sAMAccountName, Exchange Online alias).
    .OUTPUTS
        An object with Settings, Plan (one row per input) and Backup (current state of every resolved object).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Targets,
        [AllowEmptyString()][string]$OldDomain,
        [AllowEmptyString()][string]$NewDomain,
        [ValidateSet('AD', 'EXO')][string]$Directory = 'AD',
        [ValidateSet('Smtp', 'UpnOnly', 'RoutingAddress', 'TargetAddress', 'ClearTargetAddress')][string]$Change = 'Smtp',
        [switch]$UpdateUpn,
        [ValidateSet('SmtpPrefix', 'KeepUpnPrefix')][string]$UpnMode = 'SmtpPrefix',
        [string]$UpnLookupSuffix,
        [string]$RoutingDomain,
        [ValidateSet('Current', 'Username')][string]$NewLocalPart = 'Current',
        [scriptblock]$OnProgress
    )

    Assert-MigConnected -Directory $Directory
    if ($UpnLookupSuffix) { $UpnLookupSuffix = ConvertTo-SmtpMigrationDomain -Domain $UpnLookupSuffix }

    $routingChange = @('RoutingAddress', 'TargetAddress', 'ClearTargetAddress') -contains $Change
    if ($routingChange) {
        if ($Directory -ne 'AD') { throw 'Hybrid mail routing changes apply to on-premises Active Directory only.' }
        if ($script:Ad.Mode -ne 'Demo' -and -not ($script:Ad.ExtraProperties -contains 'targetAddress')) {
            throw 'This forest has no Exchange attributes (targetAddress), so hybrid mail routing cannot be changed here.'
        }
        if ($Change -ne 'ClearTargetAddress') {
            $RoutingDomain = ConvertTo-SmtpMigrationDomain -Domain $RoutingDomain
            if ($RoutingDomain -notlike '*.onmicrosoft.com') {
                throw "'$RoutingDomain' is not a Microsoft 365 routing domain. It normally looks like yourtenant.mail.onmicrosoft.com (see Accepted domains in the Exchange admin center)."
            }
            if ($script:Cloud.Connected -and -not (@($script:Cloud.AcceptedDomains) -icontains $RoutingDomain)) {
                throw "'$RoutingDomain' is not an accepted domain in your Microsoft 365 tenant. Check the spelling in the Exchange admin center (Accepted domains)."
            }
        }
        else { $RoutingDomain = '' }
        $OldDomain = ''
        $NewDomain = ''
        $UpdateUpn = $false
    }
    else {
        $OldDomain = ConvertTo-SmtpMigrationDomain -Domain $OldDomain
        $NewDomain = ConvertTo-SmtpMigrationDomain -Domain $NewDomain
        $RoutingDomain = ''

        if ($OldDomain -eq $NewDomain) {
            throw 'The old and new domains are the same. Nothing can be changed.'
        }

        if ($script:Cloud.Connected -and -not (@($script:Cloud.AcceptedDomains) -icontains $NewDomain)) {
            throw "'$NewDomain' is not an accepted domain in your Microsoft 365 tenant. Add and verify it in the Microsoft 365 admin center first, otherwise Exchange Online will drop the new addresses."
        }
    }

    if ($UpdateUpn -or $Change -eq 'UpnOnly') {
        $suffixes = @(Get-MigUpnSuffixes -Directory $Directory)
        if (-not ($suffixes -icontains $NewDomain)) {
            if ($Directory -eq 'EXO') {
                throw "UPN updates were requested, but '$NewDomain' is not a domain in your Microsoft 365 tenant."
            }
            throw "Sign-in name (UPN) changes were requested, but '$NewDomain' is not a UPN suffix in this forest. Add it in Active Directory Domains and Trusts first, or turn UPN changes off."
        }
    }

    $plan = New-Object System.Collections.Generic.List[object]
    $backup = New-Object System.Collections.Generic.List[object]
    $seenGuids = @{}
    # Addresses and sign-in names already promised to an earlier READY row of this same list.
    $claimed = @{}
    $claimConflicts = {
        param([string[]]$Wanted, [string]$Who)
        foreach ($w in @($Wanted)) {
            if (-not $w) { continue }
            $k = $w.ToLowerInvariant()
            if ($claimed.ContainsKey($k)) { "$w is also given to '$($claimed[$k])' earlier in this list" }
        }
    }
    $claim = {
        param([string[]]$Wanted, [string]$Who)
        foreach ($w in @($Wanted)) { if ($w) { $claimed[$w.ToLowerInvariant()] = $Who } }
    }

    $rows = @($Targets)
    $total = $rows.Count
    $index = 0

    foreach ($row in $rows) {
        $index++
        $identifier = Get-MigRowIdentifier -Row $row
        Invoke-MigProgress -Callback $OnProgress -Index $index -Total $total -Text "Checking $identifier"

        try {
            $migrate = (Get-MigString $row 'Migrate').Trim()
            if ($migrate -and @('n', 'no', 'false', '0', 'skip', 'exclude') -contains $migrate.ToLowerInvariant()) {
                $plan.Add((New-MigPlanItem @{ Directory = $Directory; InputIdentifier = $identifier; Status = 'EXCLUDED'; Reason = "Marked Migrate=$migrate in the input list." }))
                continue
            }

            $resolved = Resolve-SmtpMigrationTarget -Row $row -Directory $Directory -UpnLookupSuffix $UpnLookupSuffix

            if ($resolved.Status -ne 'Found') {
                $plan.Add((New-MigPlanItem @{ Directory = $Directory; InputIdentifier = $identifier; Status = 'SKIP'; Reason = $resolved.Reason }))
                continue
            }

            $obj = $resolved.Object
            $isGroup = [bool]$resolved.IsGroup
            $guid = Get-MigString $obj 'ObjectGUID'
            $proxies = @(Get-MigProxyList -AdObject $obj)
            $recipientType = Get-MigString $obj 'RecipientTypeDetails'

            $base = @{
                Directory            = $Directory
                InputIdentifier      = $identifier
                ObjectType           = $(if ($isGroup) { 'Group' } else { 'User' })
                Name                 = Get-MigString $obj 'Name'
                SamAccountName       = Get-MigString $obj 'sAMAccountName'
                ObjectGUID           = $guid
                DistinguishedName    = Get-MigString $obj 'DistinguishedName'
                CurrentMail          = Get-MigString $obj 'mail'
                CurrentUPN           = $(if ($isGroup) { '' } else { Get-MigString $obj 'UserPrincipalName' })
                RecipientTypeDetails = $recipientType
            }

            $skip = {
                param([string]$Reason, [hashtable]$Extra)
                $values = $base.Clone()
                if ($Extra) { foreach ($k in $Extra.Keys) { $values[$k] = $Extra[$k] } }
                $values['Status'] = 'SKIP'
                $values['Reason'] = $Reason
                $plan.Add((New-MigPlanItem $values))
            }

            if ($seenGuids.ContainsKey($guid)) {
                & $skip "Duplicate: this is the same object as input '$($seenGuids[$guid])'."
                continue
            }
            $seenGuids[$guid] = $identifier

            if ($Directory -eq 'EXO') {
                if ([bool](Get-MigProp $obj 'IsDirSynced')) {
                    & $skip 'Synced from on-premises AD. Change it with the Active Directory migration instead (Exchange Online cannot edit synced objects).'
                    continue
                }
                if (-not ($script:CloudSupportedTypes -contains $recipientType)) {
                    & $skip "Recipient type '$recipientType' is not supported."
                    continue
                }
            }

            $backup.Add([pscustomobject]@{
                    Directory            = $Directory
                    ObjectType           = $base.ObjectType
                    Name                 = $base.Name
                    SamAccountName       = $base.SamAccountName
                    DistinguishedName    = $base.DistinguishedName
                    ObjectGUID           = $guid
                    RecipientTypeDetails = $recipientType
                    UserPrincipalName    = $base.CurrentUPN
                    Mail                 = $base.CurrentMail
                    TargetAddress        = $(if ($Directory -eq 'AD') { Get-MigString $obj 'targetAddress' } else { '' })
                    ProxyAddresses       = [string[]]$proxies
                })

            $upnCapable = (-not $isGroup) -and ($Directory -eq 'AD' -or ($script:CloudMailboxTypes -contains $recipientType) -or $recipientType -eq 'MailUser')

            if ($routingChange) {
                $values = Get-MigRoutingProposal -Object $obj -Proxies $proxies -IsGroup $isGroup -Change $Change -RoutingDomain $RoutingDomain
                if ($values.Status -eq 'SKIP') { & $skip $values.Reason $values.Extra; continue }
                $routingConflicts = @()
                if ($values.Extra['NewAliases']) {
                    $routingConflicts = @(Get-MigConflicts -Addresses @($values.Extra['NewAliases']) -ExcludeObjectGUID $guid -Directory AD)
                }
                if ($routingConflicts.Count -gt 0) { & $skip "Routing address already in use: $($routingConflicts -join ' | ')" $values.Extra; continue }
                $ready = $base.Clone()
                foreach ($k in $values.Extra.Keys) { $ready[$k] = $values.Extra[$k] }
                $ready['Status'] = 'READY'
                $ready['Reason'] = $values.Reason
                $plan.Add((New-MigPlanItem $ready))
                continue
            }

            if ($Change -eq 'UpnOnly') {
                if (-not $upnCapable) { & $skip 'Groups and this kind of recipient have no sign-in name.'; continue }
                $upnParts = Split-MigAddress -Address $base.CurrentUPN
                if ($null -eq $upnParts) { & $skip 'This account has no sign-in name (UPN).'; continue }
                if ($upnParts.Domain -ieq $NewDomain) { & $skip "Already migrated: the sign-in name already uses @$NewDomain."; continue }
                if ($upnParts.Domain -ine $OldDomain) { & $skip "The sign-in name does not use @$OldDomain."; continue }
                $proposedUpnOnly = "$($upnParts.Local)@$NewDomain"
                $upnOnlyConflicts = @(Get-MigConflicts -Addresses @($proposedUpnOnly) -ExcludeObjectGUID $guid -Directory $Directory)
                if ($upnOnlyConflicts.Count -gt 0) { & $skip "Proposed sign-in name already in use: $($upnOnlyConflicts -join ' | ')" @{ ProposedUPN = $proposedUpnOnly }; continue }
                $upnOnlyClash = @(& $claimConflicts @($proposedUpnOnly) $identifier)
                if ($upnOnlyClash.Count -gt 0) { & $skip "Proposed sign-in name clashes inside this list: $($upnOnlyClash -join ' | ')" @{ ProposedUPN = $proposedUpnOnly }; continue }
                & $claim @($proposedUpnOnly) $identifier
                $values = $base.Clone()
                $values['ProposedUPN'] = $proposedUpnOnly
                $values['CurrentPrimarySMTP'] = (@(Get-MigPrimarySmtp -ProxyAddresses $proxies) -join ', ') -replace '^SMTP:', ''
                $values['TargetDomain'] = $NewDomain
                $values['Status'] = 'READY'
                $plan.Add((New-MigPlanItem $values))
                continue
            }

            $primaries = @(Get-MigPrimarySmtp -ProxyAddresses $proxies)
            if ($primaries.Count -ne 1) {
                & $skip "Expected exactly one primary (uppercase SMTP:) address but found $($primaries.Count)."
                continue
            }

            $currentPrimary = $primaries[0].Substring(5)
            $parts = Split-MigAddress -Address $currentPrimary
            if ($null -eq $parts) {
                & $skip "The primary address '$currentPrimary' is not a valid email address." @{ CurrentPrimarySMTP = $currentPrimary }
                continue
            }

            $mapped = Get-MigRowNewAddress -Row $row
            if ($mapped) {
                # Explicit new address for this person (not just a domain swap).
                $mappedParts = Split-MigAddress -Address $mapped
                if ($null -eq $mappedParts -or $mapped -match '\s' -or $mapped.Contains(':')) {
                    & $skip "The new address '$mapped' given in the list is not a valid email address." @{ CurrentPrimarySMTP = $currentPrimary }
                    continue
                }
                $targetDomain = $mappedParts.Domain.ToLowerInvariant()
                if ($script:Cloud.Connected -and -not (@($script:Cloud.AcceptedDomains) -icontains $targetDomain)) {
                    & $skip "The new address '$mapped' is not on an accepted domain of your Microsoft 365 tenant." @{ CurrentPrimarySMTP = $currentPrimary }
                    continue
                }
                if ($currentPrimary -ieq $mapped) {
                    & $skip "Already migrated: the primary address is already $mapped." @{ CurrentPrimarySMTP = $currentPrimary }
                    continue
                }
                $newPrimary = "$($mappedParts.Local)@$targetDomain"
            }
            else {
                if ($parts.Domain -ieq $NewDomain) {
                    & $skip "Already migrated: the primary address already uses @$NewDomain." @{ CurrentPrimarySMTP = $currentPrimary }
                    continue
                }

                if ($parts.Domain -ine $OldDomain) {
                    & $skip "The primary address does not use @$OldDomain." @{ CurrentPrimarySMTP = $currentPrimary }
                    continue
                }

                $targetDomain = $NewDomain
                $localPart = $parts.Local
                if ($NewLocalPart -eq 'Username') {
                    $localPart = (Get-MigString $obj 'sAMAccountName').Trim()
                    if (-not $localPart -or $localPart -notmatch '^[A-Za-z0-9!#$%&''*+/=?^_`{|}~.-]+$' -or $localPart.StartsWith('.') -or $localPart.EndsWith('.')) {
                        & $skip "The logon name '$localPart' cannot be used as the first part of an email address." @{ CurrentPrimarySMTP = $currentPrimary }
                        continue
                    }
                    $localPart = $localPart.ToLowerInvariant()
                }
                $newPrimary = "$localPart@$NewDomain"
            }

            $newAddresses = @(Get-MigNewDomainAddresses -ProxyAddresses $proxies -OldDomain $OldDomain -NewDomain $targetDomain -NewPrimary $newPrimary)
            # An address chosen in How to fix replaces the one that was taken. The extra new-domain
            # addresses that something else already holds are left off, so the row can go ahead.
            $leftOff = @()
            if ($mapped -and (Get-MigString $row 'AddressChosenInApp') -eq 'Yes') {
                foreach ($a in @($newAddresses | Where-Object { $_ -ine $newPrimary })) {
                    if (@(Get-MigConflicts -Addresses @($a) -ExcludeObjectGUID $guid -Directory $Directory).Count -gt 0) { $leftOff += $a }
                }
                $newAddresses = @($newAddresses | Where-Object { $leftOff -inotcontains $_ })
            }
            $aliases = @($newAddresses | Where-Object { $_ -ine $newPrimary }) -join '; '

            $proposal = @{ CurrentPrimarySMTP = $currentPrimary; ProposedPrimarySMTP = $newPrimary; ProposedMail = $newPrimary; NewAliases = $aliases; TargetDomain = $targetDomain }

            $conflicts = @(Get-MigConflicts -Addresses $newAddresses -ExcludeObjectGUID $guid -Directory $Directory)
            if ($conflicts.Count -gt 0) {
                & $skip "Address already in use: $($conflicts -join ' | ')" $proposal
                continue
            }

            # A row can keep its sign-in name while the rest of the list changes: UpdateUpn = No.
            # A row can never switch the change on; that is the option of the whole check.
            $rowUpn = [bool]$UpdateUpn
            $rowKeepsUpn = $false
            $rowChoice = (Get-MigString $row 'UpdateUpn').Trim().ToLowerInvariant()
            if ($rowUpn -and $upnCapable -and $rowChoice -and @('n', 'no', 'false', '0') -contains $rowChoice) { $rowUpn = $false; $rowKeepsUpn = $true }

            if ($rowUpn -and $upnCapable) {
                $proposedUpn = Get-MigProposedUpn -CurrentUpn $base.CurrentUPN -NewPrimary $newPrimary -NewDomain $targetDomain -Mode $UpnMode
                if (-not $proposedUpn) {
                    & $skip "Could not work out a new UPN from the current UPN '$($base.CurrentUPN)'." $proposal
                    continue
                }
                $proposal['ProposedUPN'] = $proposedUpn

                if ($proposedUpn -ine $newPrimary) {
                    $upnConflicts = @(Get-MigConflicts -Addresses @($proposedUpn) -ExcludeObjectGUID $guid -Directory $Directory)
                    if ($upnConflicts.Count -gt 0) {
                        & $skip "Proposed UPN already in use: $($upnConflicts -join ' | ')" $proposal
                        continue
                    }
                }
            }

            $wanted = @($newAddresses)
            if ($proposal.ContainsKey('ProposedUPN') -and $proposal['ProposedUPN']) { $wanted += [string]$proposal['ProposedUPN'] }
            $clash = @(& $claimConflicts $wanted $identifier)
            if ($clash.Count -gt 0) {
                & $skip "Address clashes inside this list: $($clash -join ' | ')" $proposal
                continue
            }
            & $claim $wanted $identifier

            $values = $base.Clone()
            foreach ($k in $proposal.Keys) { $values[$k] = $proposal[$k] }
            $values['Status'] = 'READY'
            if ($Directory -eq 'AD' -and [bool](Get-MigProp $obj 'AddressPolicyEnabled')) {
                $values['Reason'] = 'Note: an Exchange email address policy applies to this account. If an on-premises Exchange server still applies policies, update the policy to the new domain (or untick "Automatically update email addresses") or it may switch the address back.'
            }
            if ($rowKeepsUpn) { $values['Reason'] = ('Note: the sign-in name is kept (UpdateUpn = No in the list). ' + [string]$values['Reason']).Trim() }
            if ($mapped -and (Get-MigString $row 'AddressChosenInApp') -eq 'Yes') {
                $chosen = "Note: $newPrimary was chosen in How to fix."
                if ($leftOff.Count) { $chosen += " Not added because something else has it: $($leftOff -join ', ')." }
                $values['Reason'] = ($chosen + ' ' + [string]$values['Reason']).Trim()
            }
            $plan.Add((New-MigPlanItem $values))
        }
        catch {
            $plan.Add((New-MigPlanItem @{ Directory = $Directory; InputIdentifier = $identifier; Status = 'ERROR'; Reason = "Lookup failed: $($_.Exception.Message)" }))
        }
    }

    return [pscustomobject]@{
        Settings = [pscustomobject]@{
            Directory  = $Directory
            Change     = $Change
            OldDomain  = $OldDomain
            NewDomain  = $NewDomain
            UpdateUpn  = [bool]$UpdateUpn
            UpnMode    = $UpnMode
            RoutingDomain = $RoutingDomain
            NewLocalPart  = $NewLocalPart
            Server     = Get-MigDirectoryServer -Directory $Directory
            Mode       = Get-MigDirectoryMode -Directory $Directory
            CreatedUtc = (Get-Date).ToUniversalTime().ToString('o')
        }
        Plan     = $plan.ToArray()
        Backup   = $backup.ToArray()
    }
}

function Get-SmtpMigrationSummary {
    param([Parameter(Mandatory = $true)]$Preflight)

    $plan = @($Preflight.Plan)
    return [pscustomobject]@{
        Total  = $plan.Count
        Ready    = @($plan | Where-Object { $_.Status -eq 'READY' }).Count
        Skip     = @($plan | Where-Object { $_.Status -eq 'SKIP' }).Count
        Errors   = @($plan | Where-Object { $_.Status -eq 'ERROR' }).Count
        Excluded = @($plan | Where-Object { $_.Status -eq 'EXCLUDED' }).Count
    }
}

function New-SmtpMigrationOutputFolder {
    param([string]$Root, [string]$Label = 'Run')

    if ([string]::IsNullOrWhiteSpace($Root)) {
        $Root = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'SMTP-Migration'
    }
    $folder = Join-Path $Root ($Label + '-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
    New-Item -ItemType Directory -Path $folder -Force | Out-Null
    return $folder
}

function Save-SmtpMigrationPreflight {
    <#
    .SYNOPSIS
        Writes the backup (JSON for rollback + CSV for reading) and the preflight plan CSV.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)]$Preflight, [Parameter(Mandatory = $true)][string]$OutputFolder)

    if (-not (Test-Path -LiteralPath $OutputFolder)) {
        New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null
    }

    $paths = [pscustomobject]@{
        Folder     = $OutputFolder
        BackupJson = Join-Path $OutputFolder 'PreChange-Backup.json'
        BackupCsv  = Join-Path $OutputFolder 'PreChange-Backup.csv'
        PlanCsv    = Join-Path $OutputFolder 'Preflight-Plan.csv'
        ResultsCsv = Join-Path $OutputFolder 'PostChange-Results.csv'
    }

    $document = [pscustomobject]@{
        FormatVersion = 3
        Tool          = 'SmtpMigration'
        Kind          = 'Addresses'
        Settings      = $Preflight.Settings
        Objects       = @($Preflight.Backup)
    }
    $document | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $paths.BackupJson -Encoding UTF8

    $csvRows = @($Preflight.Backup | ForEach-Object {
            [pscustomobject]@{
                Directory            = $_.Directory
                ObjectType           = $_.ObjectType
                Name                 = $_.Name
                SamAccountName       = $_.SamAccountName
                DistinguishedName    = $_.DistinguishedName
                ObjectGUID           = $_.ObjectGUID
                RecipientTypeDetails = $_.RecipientTypeDetails
                UserPrincipalName    = $_.UserPrincipalName
                Mail                 = $_.Mail
                TargetAddress        = Get-MigString $_ 'TargetAddress'
                ProxyAddresses       = (@($_.ProxyAddresses) -join ';')
            }
        })
    Write-MigCsv -Rows $csvRows -Path $paths.BackupCsv
    Write-MigCsv -Rows @($Preflight.Plan) -Path $paths.PlanCsv

    return $paths
}

function Write-MigCsv {
    param([AllowEmptyCollection()][object[]]$Rows, [string]$Path)

    if (@($Rows).Count -gt 0) {
        $Rows | Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding UTF8
    }
    else {
        Set-Content -LiteralPath $Path -Value '' -Encoding UTF8
    }
}

# =============================================================================
# Apply
# =============================================================================

function Invoke-SmtpMigrationApply {
    <#
    .SYNOPSIS
        Applies the READY rows of a preflight. Requires -Confirmation 'APPLY' (case-sensitive).
    .DESCRIPTION
        Each object is re-read and re-checked immediately before it is written, then
        read back and verified. A failure on one object does not stop the others.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Preflight,
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Confirmation,
        [scriptblock]$OnProgress
    )

    if ($Confirmation -cne 'APPLY') {
        throw 'Confirmation must be exactly APPLY (uppercase). No changes were made.'
    }

    $settings = $Preflight.Settings
    $directory = $(if ($settings.PSObject.Properties['Directory'] -and $settings.Directory) { [string]$settings.Directory } else { 'AD' })
    Assert-MigConnected -Directory $directory

    $mode = Get-MigDirectoryMode -Directory $directory
    $server = Get-MigDirectoryServer -Directory $directory
    if ($settings.Mode -ne $mode -or $settings.Server -ne $server) {
        throw "This preflight was made against '$($settings.Server)' ($($settings.Mode)) but the current connection is '$server' ($mode). Run preflight again."
    }

    $oldDomain = $settings.OldDomain
    $change = $(if ($settings.PSObject.Properties['Change'] -and $settings.Change) { [string]$settings.Change } else { 'Smtp' })

    $ready = @($Preflight.Plan | Where-Object { $_.Status -eq 'READY' })
    $results = New-Object System.Collections.Generic.List[object]
    $index = 0

    foreach ($item in $ready) {
        $index++
        Invoke-MigProgress -Callback $OnProgress -Index $index -Total $ready.Count -Text "Updating $($item.SamAccountName)"

        $doUpn = [bool]$settings.UpdateUpn -and -not [string]::IsNullOrWhiteSpace($item.ProposedUPN)
        $written = $false
        $addressesDone = $false
        $upnResult = $(if ($doUpn) { 'Pending' } elseif ($item.ObjectType -eq 'Group') { 'Not applicable' } else { 'Not requested' })

        $newDomain = $(if ($item.PSObject.Properties['TargetDomain'] -and $item.TargetDomain) { [string]$item.TargetDomain } else { [string]$settings.NewDomain })

        try {
            $obj = Get-MigObject -ObjectGUID $item.ObjectGUID -Directory $directory

            if (@('RoutingAddress', 'TargetAddress', 'ClearTargetAddress') -contains $change) {
                $upnResult = 'Not requested'
                $liveProxies = @(Get-MigProxyList -AdObject $obj)
                $livePrimaries = @(Get-MigPrimarySmtp -ProxyAddresses $liveProxies)
                $livePrimaryNow = $(if ($livePrimaries.Count -eq 1) { $livePrimaries[0].Substring(5) } else { '' })
                $liveTarget = Get-MigString $obj 'targetAddress'
                if ($livePrimaryNow -ine $item.CurrentPrimarySMTP -or $liveTarget -cne [string]$item.CurrentTargetAddress) {
                    throw "The object changed after preflight (primary '$livePrimaryNow', targetAddress '$liveTarget'). Nothing was written."
                }
                if ($change -eq 'ClearTargetAddress' -and -not (Get-MigString $obj 'HomeMDB')) {
                    throw 'The account no longer has an on-premises mailbox. Nothing was written.'
                }
                if ($change -eq 'TargetAddress' -and (Get-MigString $obj 'HomeMDB')) {
                    throw 'The account now has an on-premises mailbox. Nothing was written.'
                }
                $routingAddress = [string]$item.NewAliases
                if ($routingAddress) {
                    $routingConflictsNow = @(Get-MigConflicts -Addresses @($routingAddress) -ExcludeObjectGUID $item.ObjectGUID -Directory AD)
                    if ($routingConflictsNow.Count -gt 0) { throw "Address conflict appeared after preflight: $($routingConflictsNow -join ' | '). Nothing was written." }
                }

                $written = $true
                if ($routingAddress -and -not ($liveProxies -icontains "smtp:$routingAddress")) {
                    Set-MigProxyAndMail -ObjectGUID $item.ObjectGUID -Directory AD -ProxyAddresses @($liveProxies + @("smtp:$routingAddress")) -Mail (Get-MigString $obj 'mail')
                }
                if ($change -ne 'RoutingAddress') {
                    Set-MigTargetAddress -ObjectGUID $item.ObjectGUID -TargetAddress ([string]$item.ProposedTargetAddress)
                }

                $verifyRouting = Get-MigObject -ObjectGUID $item.ObjectGUID -Directory AD
                $verifyRoutingProxies = @(Get-MigProxyList -AdObject $verifyRouting)
                foreach ($original in $liveProxies) {
                    if (-not ($verifyRoutingProxies -ccontains $original)) { throw "Verification failed: address '$original' is missing." }
                }
                if ($routingAddress -and -not ($verifyRoutingProxies -icontains "smtp:$routingAddress")) { throw "Verification failed: routing address '$routingAddress' is missing." }
                if ($change -ne 'RoutingAddress' -and (Get-MigString $verifyRouting 'targetAddress') -cne [string]$item.ProposedTargetAddress) {
                    throw "Verification failed: targetAddress is '$(Get-MigString $verifyRouting 'targetAddress')' instead of '$($item.ProposedTargetAddress)'."
                }
                $results.Add([pscustomobject]@{
                        Directory = $directory; ObjectType = $item.ObjectType; Name = $item.Name; SamAccountName = $item.SamAccountName
                        OldPrimarySMTP = $item.CurrentPrimarySMTP; NewPrimarySMTP = $item.CurrentPrimarySMTP; Mail = Get-MigString $verifyRouting 'mail'
                        UPN = Get-MigString $verifyRouting 'UserPrincipalName'; UPNResult = $upnResult; TargetAddress = Get-MigString $verifyRouting 'targetAddress'
                        Result = 'SUCCESS'; PartialChange = 'No'; Error = ''; ObjectGUID = $item.ObjectGUID
                    })
                continue
            }

            if ($change -eq 'UpnOnly') {
                $upnResult = 'Pending'
                if ((Get-MigString $obj 'UserPrincipalName') -cne $item.CurrentUPN) {
                    throw "The object changed after preflight. Sign-in name is now '$(Get-MigString $obj 'UserPrincipalName')', expected '$($item.CurrentUPN)'. Nothing was written."
                }
                $upnConflictsNow = @(Get-MigConflicts -Addresses @($item.ProposedUPN) -ExcludeObjectGUID $item.ObjectGUID -Directory $directory)
                if ($upnConflictsNow.Count -gt 0) { throw "Sign-in name conflict appeared after preflight: $($upnConflictsNow -join ' | '). Nothing was written." }
                $written = $true
                Set-MigUpn -ObjectGUID $item.ObjectGUID -UserPrincipalName $item.ProposedUPN -Directory $directory
                $upnResult = 'Updated'
                $verifyUpnOnly = Get-MigObject -ObjectGUID $item.ObjectGUID -Directory $directory
                if ((Get-MigString $verifyUpnOnly 'UserPrincipalName') -ine $item.ProposedUPN) {
                    throw "Verification failed: sign-in name is '$(Get-MigString $verifyUpnOnly 'UserPrincipalName')' instead of '$($item.ProposedUPN)'."
                }
                $results.Add([pscustomobject]@{
                        Directory = $directory; ObjectType = $item.ObjectType; Name = $item.Name; SamAccountName = $item.SamAccountName
                        OldPrimarySMTP = $item.CurrentPrimarySMTP; NewPrimarySMTP = $item.CurrentPrimarySMTP; Mail = Get-MigString $verifyUpnOnly 'mail'
                        UPN = Get-MigString $verifyUpnOnly 'UserPrincipalName'; UPNResult = $upnResult; TargetAddress = Get-MigString $verifyUpnOnly 'targetAddress'; Result = 'SUCCESS'; PartialChange = 'No'; Error = ''; ObjectGUID = $item.ObjectGUID
                    })
                continue
            }

            $proxies = @(Get-MigProxyList -AdObject $obj)
            $primaries = @(Get-MigPrimarySmtp -ProxyAddresses $proxies)
            $livePrimary = $(if ($primaries.Count -eq 1) { $primaries[0].Substring(5) } else { '' })

            if ($primaries.Count -ne 1 -or $livePrimary -ine $item.CurrentPrimarySMTP) {
                throw "The object changed after preflight. Primary is now '$livePrimary', expected '$($item.CurrentPrimarySMTP)'. Nothing was written."
            }

            if ($doUpn -and $item.ObjectType -ne 'Group' -and (Get-MigString $obj 'UserPrincipalName') -cne [string]$item.CurrentUPN) {
                throw "The object changed after preflight. Sign-in name is now '$(Get-MigString $obj 'UserPrincipalName')', expected '$($item.CurrentUPN)'. Nothing was written."
            }

            $oldAddressesBefore = @(Get-MigDomainAddresses -ProxyAddresses $proxies -Domain $oldDomain)
            $newAddresses = @(Get-MigNewDomainAddresses -ProxyAddresses $proxies -OldDomain $oldDomain -NewDomain $newDomain -NewPrimary $item.ProposedPrimarySMTP)

            $toCheck = @($newAddresses)
            if ($doUpn -and ($item.ProposedUPN -ine $item.ProposedPrimarySMTP)) { $toCheck += $item.ProposedUPN }
            $conflicts = @(Get-MigConflicts -Addresses $toCheck -ExcludeObjectGUID $item.ObjectGUID -Directory $directory)
            if ($conflicts.Count -gt 0) {
                throw "Address conflict appeared after preflight: $($conflicts -join ' | '). Nothing was written."
            }

            $newProxies = @(New-MigProxyAddressSet -ProxyAddresses $proxies -OldPrimary $item.CurrentPrimarySMTP -NewPrimary $item.ProposedPrimarySMTP -OldDomain $oldDomain -NewDomain $newDomain)

            $written = $true    # from here on a failure may leave a partial change
            Set-MigProxyAndMail -ObjectGUID $item.ObjectGUID -Directory $directory -ProxyAddresses $newProxies -Mail $item.ProposedPrimarySMTP
            $addressesDone = $true

            if ($doUpn) {
                if ((Get-MigString $obj 'UserPrincipalName') -ceq $item.ProposedUPN) {
                    $upnResult = 'Already correct'
                }
                else {
                    Set-MigUpn -ObjectGUID $item.ObjectGUID -UserPrincipalName $item.ProposedUPN -Directory $directory
                    $upnResult = 'Updated'
                }
            }

            # Read back and verify everything.
            $verify = Get-MigObject -ObjectGUID $item.ObjectGUID -Directory $directory
            $verifyProxies = @(Get-MigProxyList -AdObject $verify)
            $verifyPrimaries = @(Get-MigPrimarySmtp -ProxyAddresses $verifyProxies)

            if ($verifyPrimaries.Count -ne 1 -or $verifyPrimaries[0].Substring(5) -ine $item.ProposedPrimarySMTP) {
                throw "Verification failed: primary is '$($verifyPrimaries -join ', ')' instead of 'SMTP:$($item.ProposedPrimarySMTP)'."
            }
            if ((Get-MigString $verify 'mail') -ine $item.ProposedPrimarySMTP) {
                throw "Verification failed: mail is '$(Get-MigString $verify 'mail')' instead of '$($item.ProposedPrimarySMTP)'."
            }
            foreach ($old in $oldAddressesBefore) {
                if (-not ($verifyProxies -icontains "smtp:$old")) {
                    throw "Verification failed: original address 'smtp:$old' is missing."
                }
            }
            foreach ($new in $newAddresses) {
                if (-not ($verifyProxies -icontains "smtp:$new")) {
                    throw "Verification failed: new-domain address '$new' is missing."
                }
            }
            foreach ($original in $proxies) {
                if ($original -inotmatch '^smtp:' -and -not ($verifyProxies -ccontains $original)) {
                    throw "Verification failed: non-SMTP address '$original' is missing."
                }
            }
            if ($doUpn -and (Get-MigString $verify 'UserPrincipalName') -ine $item.ProposedUPN) {
                throw "Verification failed: UPN is '$(Get-MigString $verify 'UserPrincipalName')' instead of '$($item.ProposedUPN)'."
            }

            $results.Add([pscustomobject]@{
                    Directory      = $directory
                    ObjectType     = $item.ObjectType
                    Name           = $item.Name
                    SamAccountName = $item.SamAccountName
                    OldPrimarySMTP = $item.CurrentPrimarySMTP
                    NewPrimarySMTP = $item.ProposedPrimarySMTP
                    Mail           = Get-MigString $verify 'mail'
                    UPN            = Get-MigString $verify 'UserPrincipalName'
                    UPNResult      = $upnResult
                    TargetAddress  = Get-MigString $verify 'targetAddress'
                    Result         = 'SUCCESS'
                    PartialChange  = 'No'
                    Error          = ''
                    ObjectGUID     = $item.ObjectGUID
                })
        }
        catch {
            if ($upnResult -eq 'Pending') { $upnResult = 'Not changed' }
            $results.Add([pscustomobject]@{
                    Directory      = $directory
                    ObjectType     = $item.ObjectType
                    Name           = $item.Name
                    SamAccountName = $item.SamAccountName
                    OldPrimarySMTP = $item.CurrentPrimarySMTP
                    NewPrimarySMTP = $item.ProposedPrimarySMTP
                    Mail           = ''
                    UPN            = ''
                    UPNResult      = $upnResult
                    TargetAddress  = ''
                    Result         = 'FAILED'
                    PartialChange  = $(if ($addressesDone) { 'YES - the addresses changed but a later step failed; roll this object back or finish it by hand' } elseif ($written) { 'POSSIBLY - check it, or roll this object back' } else { 'No' })
                    Error          = $_.Exception.Message
                    ObjectGUID     = $item.ObjectGUID
                })
        }
    }

    foreach ($r in $results) { $r }
}

function Save-SmtpMigrationResults {
    param([AllowEmptyCollection()][object[]]$Results, [Parameter(Mandatory = $true)][string]$Path)
    Write-MigCsv -Rows @($Results) -Path $Path
}

# =============================================================================
# Rollback
# =============================================================================

function Get-SmtpMigrationRollbackPlan {
    <#
    .SYNOPSIS
        Compares each object in a PreChange-Backup.json with its current state. Changes nothing.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$BackupPath,
        [string[]]$ObjectGUID,
        [scriptblock]$OnProgress,
        # Also offer to restore accounts that the run itself never changed.
        [switch]$AllObjects
    )

    if (-not (Test-Path -LiteralPath $BackupPath -PathType Leaf)) {
        throw "Backup file '$BackupPath' does not exist."
    }

    $document = Get-Content -LiteralPath $BackupPath -Raw | ConvertFrom-Json
    if ($null -eq $document -or $null -eq $document.PSObject.Properties['Objects'] -or (Get-MigString $document 'Tool') -ne 'SmtpMigration') {
        throw "'$BackupPath' is not a PreChange-Backup.json produced by this tool."
    }

    if ((Get-MigString $document 'Kind') -eq 'MailboxType') {
        foreach ($r in @(Get-MigMailboxTypeRollbackPlan -Document $document -ObjectGUID $ObjectGUID -OnProgress $OnProgress)) { $r }
        return
    }
    if ((Get-MigString $document 'Kind') -eq 'UpnSuffix') {
        foreach ($r in @(Get-MigUpnSuffixRollbackPlan -Document $document)) { $r }
        return
    }
    if ($script:FixKinds -contains (Get-MigString $document 'Kind')) {
        foreach ($r in @(Get-MigFixRollbackPlan -Document $document -BackupPath $BackupPath -ObjectGUID $ObjectGUID -OnProgress $OnProgress)) { $r }
        return
    }

    $entries = @($document.Objects | Where-Object { $null -ne $_ })
    if ($ObjectGUID) { $entries = @($entries | Where-Object { $ObjectGUID -contains $_.ObjectGUID }) }

    # The backup holds every account the check looked at, including ones the run then skipped
    # or left out. When the run's results are beside it, only accounts the run wrote to are undone,
    # so a later, unrelated change to a skipped account is never reverted by mistake.
    $changedByRun = $null
    if (-not $AllObjects) {
        $resultsPath = Join-Path (Split-Path -Parent $BackupPath) 'PostChange-Results.csv'
        if (Test-Path -LiteralPath $resultsPath -PathType Leaf) {
            $changedByRun = @{}
            foreach ($r in @(Import-Csv -LiteralPath $resultsPath)) {
                if ($null -eq $r) { continue }
                $g = Get-MigString $r 'ObjectGUID'
                if (-not $g) { continue }
                if ((Get-MigString $r 'Result') -eq 'SUCCESS' -or ((Get-MigString $r 'PartialChange') -and (Get-MigString $r 'PartialChange') -ne 'No')) { $changedByRun[$g] = $true }
            }
        }
    }

    $directories = @($entries | ForEach-Object { $(if (Get-MigString $_ 'Directory') { Get-MigString $_ 'Directory' } else { 'AD' }) } | Select-Object -Unique)
    foreach ($d in $directories) { Assert-MigConnected -Directory $d }

    $index = 0
    foreach ($entry in $entries) {
        $index++
        Invoke-MigProgress -Callback $OnProgress -Index $index -Total $entries.Count -Text "Comparing $($entry.SamAccountName)"

        $directory = $(if (Get-MigString $entry 'Directory') { Get-MigString $entry 'Directory' } else { 'AD' })
        $isGroup = $entry.ObjectType -eq 'Group'
        $rawProxies = Get-MigProp $entry 'ProxyAddresses'
        # Some PowerShell versions write an array as { "value": [...], "Count": n }.
        if ($null -ne $rawProxies -and -not ($rawProxies -is [string]) -and -not ($rawProxies -is [array]) -and $rawProxies.PSObject.Properties['value']) { $rawProxies = $rawProxies.value }
        $backupProxies = [string[]]@(@($rawProxies) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { [string]$_ })
        $badProxies = @($backupProxies | Where-Object { $_ -notmatch '^[^\s:@{}]+:\S' })
        $backupMail = Get-MigString $entry 'Mail'
        $backupUpn = Get-MigString $entry 'UserPrincipalName'
        $hasTargetBackup = ($directory -eq 'AD') -and ($null -ne $entry.PSObject.Properties['TargetAddress'])
        $backupTarget = Get-MigString $entry 'TargetAddress'

        $row = [ordered]@{
            Directory            = $directory
            ObjectType           = $entry.ObjectType
            Name                 = $entry.Name
            SamAccountName       = $entry.SamAccountName
            Status               = ''
            CurrentPrimarySMTP   = ''
            RestorePrimarySMTP   = (@(Get-MigPrimarySmtp -ProxyAddresses $backupProxies) -join ', ') -replace '^SMTP:', ''
            AddressesToRemove    = ''
            AddressesToRestore   = ''
            CurrentMail          = ''
            RestoreMail          = $backupMail
            CurrentUPN           = ''
            RestoreUPN           = $backupUpn
            CurrentTargetAddress = ''
            RestoreTargetAddress = $(if ($hasTargetBackup) { $backupTarget } else { '' })
            HasTargetBackup      = $hasTargetBackup
            Kind                 = 'Addresses'
            Note                 = ''
            ObjectGUID           = $entry.ObjectGUID
            BackupProxyAddresses = $backupProxies
        }

        if ($badProxies.Count -gt 0) {
            # Never write something that is not an address list back to a directory.
            $row.Status = 'BLOCKED'
            $row.Note = "The backup file's address list for this account cannot be read ('$($badProxies[0])'). Nothing will be restored for it."
            [pscustomobject]$row
            continue
        }

        try {
            $obj = Get-MigObject -ObjectGUID $entry.ObjectGUID -Directory $directory
        }
        catch {
            $row.Status = 'NOT FOUND'
            $row.Note = $_.Exception.Message
            [pscustomobject]$row
            continue
        }

        $current = @(Get-MigProxyList -AdObject $obj)
        $compareCurrent = $current
        $compareBackup = $backupProxies
        if ($directory -eq 'EXO') {
            # Exchange Online manages SPO:/SIP:/X500: itself; only SMTP addresses are restored.
            $compareCurrent = @($current | Where-Object { $_ -imatch '^smtp:' })
            $compareBackup = @($backupProxies | Where-Object { $_ -imatch '^smtp:' })
        }

        $currentMail = Get-MigString $obj 'mail'
        $currentUpn = $(if ($isGroup) { '' } else { Get-MigString $obj 'UserPrincipalName' })

        $toRemove = @($compareCurrent | Where-Object { $compareBackup -cnotcontains $_ })
        $toRestore = @($compareBackup | Where-Object { $compareCurrent -cnotcontains $_ })

        $row.CurrentPrimarySMTP = (@(Get-MigPrimarySmtp -ProxyAddresses $current) -join ', ') -replace '^SMTP:', ''
        $row.AddressesToRemove = $toRemove -join '; '
        $row.AddressesToRestore = $toRestore -join '; '
        $row.CurrentMail = $currentMail
        $row.CurrentUPN = $currentUpn

        # An AD sign-in name that was empty before is cleared again; Exchange Online cannot clear one.
        $upnDiffers = (-not $isGroup) -and ($backupUpn -or $directory -eq 'AD') -and ($currentUpn -cne $backupUpn)
        $mailDiffers = $(if ($directory -eq 'EXO') { $currentMail -ine $backupMail } else { $currentMail -cne $backupMail })
        $currentTarget = $(if ($directory -eq 'AD') { Get-MigString $obj 'targetAddress' } else { '' })
        $row.CurrentTargetAddress = $currentTarget
        $targetDiffers = $hasTargetBackup -and ($currentTarget -cne $backupTarget)
        $differs = ($toRemove.Count -gt 0) -or ($toRestore.Count -gt 0) -or $mailDiffers -or $upnDiffers -or $targetDiffers

        $row.Status = $(if ($differs) { 'RESTORE' } else { 'UNCHANGED' })

        $notes = New-Object System.Collections.Generic.List[string]
        $unexpected = @($toRemove | Where-Object { $_ -inotmatch '^smtp:' })
        if ($unexpected.Count -gt 0) { $notes.Add("Non-SMTP addresses added since the backup will be removed: $($unexpected -join '; ')") }
        if ($upnDiffers -and -not $backupUpn) { $notes.Add('The sign-in name (UPN) was empty before and will be cleared again.') }
        if ($upnDiffers -and $backupUpn) {
            $upnOwners = @(Get-MigConflicts -Addresses @($backupUpn) -ExcludeObjectGUID $entry.ObjectGUID -Directory $directory)
            if ($upnOwners.Count -gt 0) {
                $row.Status = 'BLOCKED'
                $notes.Add("The original UPN is now used elsewhere: $($upnOwners -join ' | ')")
            }
        }
        if ($differs -and $row.Status -eq 'RESTORE' -and $null -ne $changedByRun -and -not $changedByRun.ContainsKey([string]$entry.ObjectGUID)) {
            $row.Status = 'NOT CHANGED BY RUN'
            $notes.Insert(0, 'This run did not change this account, so it is left alone. It differs from the backup because of some other change.')
        }
        $row.Note = $notes -join ' '

        [pscustomobject]$row
    }
}

function Invoke-SmtpMigrationRollback {
    <#
    .SYNOPSIS
        Restores addresses, mail and UPN from a rollback plan. Requires -Confirmation 'ROLLBACK'.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$RollbackPlan,
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Confirmation,
        [scriptblock]$OnProgress
    )

    if ($Confirmation -cne 'ROLLBACK') {
        throw 'Confirmation must be exactly ROLLBACK (uppercase). No changes were made.'
    }

    $items = @($RollbackPlan | Where-Object { $_.Status -eq 'RESTORE' })
    $index = 0

    foreach ($item in $items) {
        $index++
        Invoke-MigProgress -Callback $OnProgress -Index $index -Total $items.Count -Text "Restoring $($item.SamAccountName)"

        $directory = $(if ($item.Directory) { [string]$item.Directory } else { 'AD' })
        $isGroup = $item.ObjectType -eq 'Group'

        if ((Get-MigString $item 'Kind') -eq 'UpnSuffix') {
            try {
                Invoke-MigUpnSuffixRollbackItem -Item $item
                [pscustomobject]@{ Directory = 'AD'; ObjectType = 'UpnSuffix'; Name = $item.Name; SamAccountName = $item.SamAccountName; Result = 'RESTORED'; Error = ''; ObjectGUID = $item.ObjectGUID }
            }
            catch {
                [pscustomobject]@{ Directory = 'AD'; ObjectType = 'UpnSuffix'; Name = $item.Name; SamAccountName = $item.SamAccountName; Result = 'FAILED'; Error = $_.Exception.Message; ObjectGUID = $item.ObjectGUID }
            }
            continue
        }

        if ($script:FixKinds -contains (Get-MigString $item 'Kind')) {
            try {
                $done = Invoke-MigFixRollbackItem -Item $item
                [pscustomobject]@{ Directory = $directory; ObjectType = $item.ObjectType; Name = $item.Name; SamAccountName = $item.SamAccountName; Result = 'RESTORED'; Error = ''; ObjectGUID = $done.ObjectGUID; Note = $done.Note }
            }
            catch {
                [pscustomobject]@{ Directory = $directory; ObjectType = $item.ObjectType; Name = $item.Name; SamAccountName = $item.SamAccountName; Result = 'FAILED'; Error = $_.Exception.Message; ObjectGUID = $item.ObjectGUID; Note = '' }
            }
            continue
        }

        if ((Get-MigString $item 'Kind') -eq 'MailboxType') {
            try {
                Invoke-MigMailboxTypeRollbackItem -Item $item
                [pscustomobject]@{ Directory = $directory; ObjectType = $item.ObjectType; Name = $item.Name; SamAccountName = $item.SamAccountName; Result = 'RESTORED'; Error = ''; ObjectGUID = $item.ObjectGUID }
            }
            catch {
                [pscustomobject]@{ Directory = $directory; ObjectType = $item.ObjectType; Name = $item.Name; SamAccountName = $item.SamAccountName; Result = 'FAILED'; Error = $_.Exception.Message; ObjectGUID = $item.ObjectGUID }
            }
            continue
        }

        try {
            Assert-MigConnected -Directory $directory
            $proxies = [string[]]@($item.BackupProxyAddresses)

            # Re-check just before writing: the account must still look as it did in the preview.
            $live = Get-MigObject -ObjectGUID $item.ObjectGUID -Directory $directory
            $liveProxies = @(Get-MigProxyList -AdObject $live)
            $liveCompare = $liveProxies
            $backupCompare = $proxies
            if ($directory -eq 'EXO') {
                $liveCompare = @($liveProxies | Where-Object { $_ -imatch '^smtp:' })
                $backupCompare = @($proxies | Where-Object { $_ -imatch '^smtp:' })
            }
            $liveToRemove = @($liveCompare | Where-Object { $backupCompare -cnotcontains $_ }) -join '; '
            $liveUpn = $(if ($isGroup) { '' } else { Get-MigString $live 'UserPrincipalName' })
            if ($liveToRemove -cne [string]$item.AddressesToRemove -or (Get-MigString $live 'mail') -cne [string]$item.CurrentMail -or $liveUpn -cne [string]$item.CurrentUPN) {
                throw 'The account changed after the undo preview. Nothing was written. Preview the backup again.'
            }

            $restoreUpn = (-not $isGroup) -and ($item.RestoreUPN -or $directory -eq 'AD') -and ($item.CurrentUPN -cne $item.RestoreUPN)
            if ($restoreUpn -and $item.RestoreUPN) {
                $upnOwnersNow = @(Get-MigConflicts -Addresses @([string]$item.RestoreUPN) -ExcludeObjectGUID $item.ObjectGUID -Directory $directory)
                if ($upnOwnersNow.Count -gt 0) { throw "The original sign-in name is now used elsewhere: $($upnOwnersNow -join ' | '). Nothing was written." }
            }

            Set-MigProxyAndMail -ObjectGUID $item.ObjectGUID -Directory $directory -ProxyAddresses $proxies -Mail $item.RestoreMail

            if ($restoreUpn) {
                Set-MigUpn -ObjectGUID $item.ObjectGUID -UserPrincipalName ([string]$item.RestoreUPN) -Directory $directory
            }

            $restoreTarget = [bool](Get-MigProp $item 'HasTargetBackup') -and ((Get-MigString $item 'CurrentTargetAddress') -cne (Get-MigString $item 'RestoreTargetAddress'))
            if ($restoreTarget) {
                Set-MigTargetAddress -ObjectGUID $item.ObjectGUID -TargetAddress (Get-MigString $item 'RestoreTargetAddress')
            }

            $verify = Get-MigObject -ObjectGUID $item.ObjectGUID -Directory $directory
            $after = @(Get-MigProxyList -AdObject $verify)
            $expected = $proxies
            if ($directory -eq 'EXO') {
                $after = @($after | Where-Object { $_ -imatch '^smtp:' })
                $expected = @($proxies | Where-Object { $_ -imatch '^smtp:' })
            }
            $missing = @($expected | Where-Object { $after -cnotcontains $_ })
            $extra = @($after | Where-Object { $expected -cnotcontains $_ })
            if ($missing.Count -gt 0 -or $extra.Count -gt 0) {
                throw "Verification failed: addresses do not match the backup (missing: $($missing -join '; '); extra: $($extra -join '; '))."
            }
            if ((Get-MigString $verify 'mail') -ine [string]$item.RestoreMail) {
                throw "Verification failed: mail is '$(Get-MigString $verify 'mail')'."
            }
            if ($restoreTarget -and (Get-MigString $verify 'targetAddress') -cne (Get-MigString $item 'RestoreTargetAddress')) {
                throw "Verification failed: targetAddress is '$(Get-MigString $verify 'targetAddress')'."
            }
            if ($restoreUpn -and (Get-MigString $verify 'UserPrincipalName') -ine [string]$item.RestoreUPN) {
                throw "Verification failed: sign-in name is '$(Get-MigString $verify 'UserPrincipalName')'."
            }

            [pscustomobject]@{ Directory = $directory; ObjectType = $item.ObjectType; Name = $item.Name; SamAccountName = $item.SamAccountName; Result = 'RESTORED'; Error = ''; ObjectGUID = $item.ObjectGUID }
        }
        catch {
            [pscustomobject]@{ Directory = $directory; ObjectType = $item.ObjectType; Name = $item.Name; SamAccountName = $item.SamAccountName; Result = 'FAILED'; Error = $_.Exception.Message; ObjectGUID = $item.ObjectGUID }
        }
    }
}

# =============================================================================
# Pilot / batch helpers, user notices, delta sync
# =============================================================================

function Set-SmtpMigrationPlanInclusion {
    <#
    .SYNOPSIS
        Excludes READY rows from (or re-includes EXCLUDED rows into) a preflight plan, for pilots and batches.
        Rows excluded by the input list (Migrate=No) or that were never READY are not affected.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Preflight,
        [Parameter(Mandatory = $true)][AllowNull()][AllowEmptyCollection()][AllowEmptyString()][string[]]$ObjectGUID,
        [Parameter(Mandatory = $true)][bool]$Include
    )

    # A selection with no usable rows arrives as $null (an empty array unrolls when a function returns it).
    $ObjectGUID = @($ObjectGUID | Where-Object { $_ })
    $changed = 0
    foreach ($item in @($Preflight.Plan)) {
        if (-not $item.ObjectGUID -or -not ($ObjectGUID -contains $item.ObjectGUID)) { continue }
        if (-not $Include -and $item.Status -eq 'READY') {
            $item.Status = 'EXCLUDED'
            $item.Reason = 'Excluded by the operator for this run.'
            $changed++
        }
        elseif ($Include -and $item.Status -eq 'EXCLUDED' -and $item.Reason -eq 'Excluded by the operator for this run.') {
            $item.Status = 'READY'
            $item.Reason = ''
            $changed++
        }
    }
    return $changed
}

function Limit-SmtpMigrationPlan {
    <#
    .SYNOPSIS
        Keeps only the first N READY rows (a pilot or one batch); the rest become EXCLUDED.
    #>
    param([Parameter(Mandatory = $true)]$Preflight, [Parameter(Mandatory = $true)][int]$First)

    $ready = @($Preflight.Plan | Where-Object { $_.Status -eq 'READY' })
    $exclude = @($ready | Select-Object -Skip $First | ForEach-Object { $_.ObjectGUID })
    return (Set-SmtpMigrationPlanInclusion -Preflight $Preflight -ObjectGUID $exclude -Include $false)
}

function Export-SmtpMigrationBatches {
    <#
    .SYNOPSIS
        Splits the READY rows into numbered CSV files (Batch-01.csv, ...) that can be loaded later as input.
    #>
    param(
        [Parameter(Mandatory = $true)]$Preflight,
        [Parameter(Mandatory = $true)][ValidateRange(1, 100000)][int]$BatchSize,
        [Parameter(Mandatory = $true)][string]$OutputFolder
    )

    $ready = @($Preflight.Plan | Where-Object { $_.Status -eq 'READY' })
    if ($ready.Count -eq 0) { return }
    if (-not (Test-Path -LiteralPath $OutputFolder)) { New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null }

    $saved = New-Object System.Collections.Generic.List[string]
    $batchNumber = 0
    for ($i = 0; $i -lt $ready.Count; $i += $BatchSize) {
        $batchNumber++
        $slice = @($ready[$i..([Math]::Min($i + $BatchSize, $ready.Count) - 1)])
        $path = Join-Path $OutputFolder ('Batch-{0:D2}.csv' -f $batchNumber)
        # A person whose sign-in name was kept in this plan keeps it when the batch is checked again.
        $planUpn = [bool](Get-MigProp $Preflight.Settings 'UpdateUpn') -and ([string](Get-MigProp $Preflight.Settings 'Change') -eq 'Smtp')
        $slice | ForEach-Object {
            $keep = $(if ($planUpn -and $_.ObjectType -eq 'User' -and [string]::IsNullOrWhiteSpace([string](Get-MigProp $_ 'ProposedUPN'))) { 'No' } else { '' })
            [pscustomobject]@{ EmailAddress = $_.CurrentPrimarySMTP; Name = $_.Name; ObjectType = $_.ObjectType; NewPrimary = $_.ProposedPrimarySMTP; Directory = $_.Directory; UpdateUpn = $keep }
        } | Export-Csv -LiteralPath $path -NoTypeInformation -Encoding UTF8
        $saved.Add($path)
        $path
    }
    # The list the app's Batches window reads: what the batches are for and what happened to each.
    $null = Save-SmtpMigrationBatchSet -Preflight $Preflight -Files $saved.ToArray() -OutputFolder $OutputFolder
}

function Get-SmtpMigrationUserNoticeList {
    <#
    .SYNOPSIS
        The people a notice goes to: one row per account that will change (READY) or was changed (SUCCESS).
    #>
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][AllowNull()][object[]]$Rows, [string]$ChangeDate)
    return @(@($Rows) | Where-Object { $_ -and (($_.PSObject.Properties['Status'] -and $_.Status -eq 'READY') -or ($_.PSObject.Properties['Result'] -and $_.Result -eq 'SUCCESS')) } | ForEach-Object {
            $old = $(if ($_.PSObject.Properties['CurrentPrimarySMTP']) { $_.CurrentPrimarySMTP } else { $_.OldPrimarySMTP })
            $new = $(if ($_.PSObject.Properties['ProposedPrimarySMTP']) { $_.ProposedPrimarySMTP } else { $_.NewPrimarySMTP })
            $upnNote = ''
            if ($_.PSObject.Properties['ProposedUPN'] -and $_.ProposedUPN) { $upnNote = "Your sign-in name changes to $($_.ProposedUPN)." }
            elseif ($_.PSObject.Properties['UPNResult'] -and $_.UPNResult -eq 'Updated') { $upnNote = "Your sign-in name is now $($_.UPN)." }
            [pscustomobject]@{
                Name           = $_.Name
                Type           = $_.ObjectType
                CurrentAddress = $old
                NewAddress     = $new
                OldStillWorks  = 'Yes - mail sent to the old address is still delivered'
                SignInChange   = $(if ($upnNote) { $upnNote } else { 'Your sign-in name does not change. Sign in exactly as before.' })
                ChangeDate     = $ChangeDate
            }
        })
}

function Get-SmtpMigrationUserNoticeText {
    <#
    .SYNOPSIS
        The notice for one person as @{ To; Subject; Body }. Without -Person it returns the
        template, with {Name}, {CurrentAddress}, {NewAddress} and {SignInChange} left as merge fields.
    #>
    param($Person, [string]$ChangeDate, [string]$Organization, [string]$Contact)
    $when = $(if ($ChangeDate) { "on $ChangeDate" } else { 'soon' })
    $help = $(if ($Contact) { $Contact } else { 'the IT help desk' })
    $name = '{Name}'; $old = '{CurrentAddress}'; $new = '{NewAddress}'; $signIn = '{SignInChange}'
    if ($Person) { $name = [string]$Person.Name; $old = [string]$Person.CurrentAddress; $new = [string]$Person.NewAddress; $signIn = [string]$Person.SignInChange }
    $lines = @(
        "Hello $name,",
        '',
        "Your email address is changing from $old to $new $when.",
        '',
        'What this means for you:',
        "  * $(Get-MigOldAddressPoint)",
        '  * Replies and new messages you send will show your new address.',
        "  * $signIn",
        '  * Please update your email signature and business cards, and give your new',
        '    address to outside contacts and any websites or vendors you use for work.',
        '  * Phones and tablets usually update on their own. If mail stops syncing,',
        "    remove and re-add the account, or contact $help.",
        '',
        "If you have questions, contact $help."
    )
    if ($Organization) { $lines += @('', $Organization) }
    $html = Get-MigNoticeHtml -Name $name -Old $old -New $new -SignIn $signIn -ChangeDate $ChangeDate -Organization $Organization -Help $help
    return [pscustomobject]@{ To = $old; Subject = "Your email address is changing $when"; Body = ($lines -join "`r`n"); Html = $html; Logo = (Get-SmtpMigrationNoticeLogo) }
}

$script:NoticeOldAddressNote = ''

function Get-MigOldAddressPoint {
    # What the notice says about the old address: the wording that was chosen, or the general one.
    param([switch]$Everyone)
    if ($script:NoticeOldAddressNote) { return $script:NoticeOldAddressNote }
    if ($Everyone) { return 'Email sent to an old address will still reach its owner. Nothing is lost.' }
    return 'Email sent to your old address will still reach you. Nothing is lost.'
}

function Format-SmtpMigrationOldAddressNote {
    <#
    .SYNOPSIS
        The sentence that says how long the old address keeps working: with no end date (Always),
        until a date (Until), or for a number of days, weeks or months after the change (For).
        None returns nothing, which leaves the general wording in the notice.
    #>
    param(
        [ValidateSet('None', 'Always', 'Until', 'For')][string]$Mode = 'None',
        $Until, [int]$Count = 0, [ValidateSet('Days', 'Weeks', 'Months')][string]$Unit = 'Months'
    )
    $after = ' After that, mail sent to it may no longer be delivered, so please give people the new address before then.'
    switch ($Mode) {
        'Always' { return 'The old address keeps working, with no end date: mail sent to it is still delivered.' }
        'Until' {
            if ($null -eq $Until -or "$Until" -eq '') { return '' }
            return "The old address keeps working until $(([datetime]$Until).ToString('dddd d MMMM yyyy')): mail sent to it is still delivered.$after"
        }
        'For' {
            if ($Count -lt 1) { return '' }
            $word = $Unit.ToLowerInvariant()
            if ($Count -eq 1) { $word = $word.TrimEnd('s') }
            return "The old address keeps working for $Count $word after the change: mail sent to it is still delivered.$after"
        }
    }
    return ''
}

function Set-SmtpMigrationNoticeOldAddressNote {
    <#
    .SYNOPSIS
        Sets (or, with no text, clears) the sentence about the old address that the user notice
        and the announcement use. The app writes the sentence only: the old address really keeps
        working for as long as the old domain and the alias stay in place.
    #>
    param([string]$Text)
    $script:NoticeOldAddressNote = ([string]$Text).Trim()
}

function Get-SmtpMigrationNoticeOldAddressNote { return $script:NoticeOldAddressNote }

function Get-SmtpMigrationAnnouncementText {
    <#
    .SYNOPSIS
        The general announcement of the change, for anyone or everyone: @{ Subject; Body; Html; Logo }.
        It names the domains, not a person, so the same message goes to all.
    .PARAMETER SignIn
        Same (sign-in names stay), Changes (they change too) or Unstated (not mentioned).
    #>
    param(
        [Parameter(Mandatory = $true)][string]$OldDomain, [Parameter(Mandatory = $true)][string]$NewDomain,
        [string]$ChangeDate, [string]$Organization, [string]$Contact,
        [ValidateSet('Same', 'Changes', 'Unstated')][string]$SignIn = 'Unstated',
        [switch]$PersonalNoticeFollows
    )
    $when = $(if ($ChangeDate) { "on $ChangeDate" } else { 'soon' })
    $help = $(if ($Contact) { $Contact } else { 'the IT help desk' })
    $old = '@' + $OldDomain.TrimStart('@'); $new = '@' + $NewDomain.TrimStart('@')
    $points = New-Object System.Collections.Generic.List[string]
    $points.Add('You do not need to do anything before the change.')
    $points.Add((Get-MigOldAddressPoint -Everyone))
    $points.Add('After the change, replies and new messages show the new address.')
    if ($SignIn -eq 'Same') { $points.Add('How you sign in does not change.') }
    elseif ($SignIn -eq 'Changes') { $points.Add('Sign-in names change in the same way: after the change, sign in with your new address. Your password stays the same.') }
    if ($PersonalNoticeFollows) { $points.Add('Everyone whose address changes also gets a separate message with their own old and new address.') }
    $points.Add('Afterwards, please update your email signature and business cards, and give your new address to outside contacts and any websites or vendors you use for work.')
    $lines = @(
        'Hello,',
        '',
        "Our email addresses are changing $when. Addresses that end in $old will end in $new.",
        "For example, name$old becomes name$new.",
        '',
        'What this means for you:'
    ) + @($points | ForEach-Object { "  * $_" }) + @('', "If you have questions, contact $help.")
    if ($Organization) { $lines += @('', $Organization) }
    $html = Get-MigNoticeHtml -Announcement -Old $old -New $new -ChangeDate $ChangeDate -Organization $Organization -Help $help -Lines $points.ToArray()
    return [pscustomobject]@{ Subject = "Our email addresses are changing $when"; Body = ($lines -join "`r`n"); Html = $html; Logo = (Get-SmtpMigrationNoticeLogo) }
}

function ConvertTo-SmtpMigrationAddressList {
    <#
    .SYNOPSIS
        Turns pasted text (or a list) into email addresses: split on spaces, commas, semicolons
        and new lines, "Name <address>" accepted, duplicates removed. Returns Valid and Invalid.
    #>
    param([AllowEmptyCollection()][AllowNull()][string[]]$Text)
    $valid = New-Object System.Collections.Generic.List[string]
    $invalid = New-Object System.Collections.Generic.List[string]
    $seen = @{}
    foreach ($piece in @((@($Text) -join "`n") -split '[\s,;]+')) {
        $a = ([string]$piece).Trim().Trim('<', '>', '"', "'")
        if (-not $a -or $a.StartsWith('#')) { continue }
        if ($a -notmatch '@') { continue }      # a word of a display name, not an address
        if ($a -match '^[^@\s<>]+@[^@\s<>]+\.[^@\s<>.]+$') {
            if (-not $seen.ContainsKey($a.ToLowerInvariant())) { $seen[$a.ToLowerInvariant()] = $true; $valid.Add($a) }
        }
        else { $invalid.Add($a) }
    }
    return [pscustomobject]@{ Valid = $valid.ToArray(); Invalid = $invalid.ToArray() }
}

function Export-SmtpMigrationAnnouncement {
    <#
    .SYNOPSIS
        Saves the announcement: Announcement.html and .txt, the recipients as CSV, and drafts
        (Announcement-01.eml, ...) that open in Outlook with the recipients in Bcc, at most 400
        per draft, so nobody sees the list. Nothing is sent.
    #>
    param(
        [Parameter(Mandatory = $true)]$Announcement,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$Recipients,
        [Parameter(Mandatory = $true)][string]$OutputFolder,
        [int]$PerDraft = 400
    )
    $folder = Join-Path $OutputFolder 'Announcement'
    if (-not (Test-Path -LiteralPath $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }
    Get-ChildItem -LiteralPath $folder -Filter 'Announcement-*.eml' -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $page = [string]$Announcement.Html
    if ($Announcement.Logo) { $page = $page.Replace("cid:$($Announcement.Logo.ContentId)", [string]$Announcement.Logo.DataUri) }
    $htmlPath = Join-Path $folder 'Announcement.html'
    [System.IO.File]::WriteAllText($htmlPath, $page, $utf8)
    [System.IO.File]::WriteAllText((Join-Path $folder 'Announcement.txt'), "Subject: $($Announcement.Subject)`r`n`r`n$($Announcement.Body)`r`n", (New-Object System.Text.UTF8Encoding($true)))
    $list = @($Recipients | Where-Object { $_ })
    $csv = Join-Path $folder 'Announcement-Recipients.csv'
    @($list | ForEach-Object { [pscustomobject]@{ EmailAddress = $_ } }) | Export-Csv -LiteralPath $csv -NoTypeInformation -Encoding UTF8
    $subject64 = [Convert]::ToBase64String($utf8.GetBytes([string]$Announcement.Subject))
    $body64 = [Convert]::ToBase64String($utf8.GetBytes([string]$Announcement.Body), 'InsertLineBreaks')
    $html64 = [Convert]::ToBase64String($utf8.GetBytes([string]$Announcement.Html), 'InsertLineBreaks')
    $drafts = New-Object System.Collections.Generic.List[string]
    for ($i = 0; $i -lt $list.Count; $i += $PerDraft) {
        $slice = @($list[$i..([Math]::Min($i + $PerDraft, $list.Count) - 1)] | ForEach-Object { ([string]$_) -replace '[\r\n,;]', '' })
        $edge = '=_SmtpMigrationAnnouncement_' + [Guid]::NewGuid().ToString('N')
        $both = "--$edge`r`nContent-Type: text/plain; charset=utf-8`r`nContent-Transfer-Encoding: base64`r`n`r`n$body64`r`n" +
            "--$edge`r`nContent-Type: text/html; charset=utf-8`r`nContent-Transfer-Encoding: base64`r`n`r`n$html64`r`n--$edge--`r`n"
        $head = "Bcc: $($slice -join ",`r`n ")`r`nSubject: =?utf-8?B?${subject64}?=`r`nX-Unsent: 1`r`nMIME-Version: 1.0`r`n"
        if ($Announcement.Logo) {
            $outer = '=_SmtpMigrationAnnouncementRel_' + [Guid]::NewGuid().ToString('N')
            $logo64 = [Convert]::ToBase64String([Convert]::FromBase64String([string]$Announcement.Logo.Base64), 'InsertLineBreaks')
            $eml = $head + "Content-Type: multipart/related; boundary=`"$outer`"; type=`"multipart/alternative`"`r`n`r`n" +
                "--$outer`r`nContent-Type: multipart/alternative; boundary=`"$edge`"`r`n`r`n" + $both +
                "--$outer`r`nContent-Type: image/png; name=`"logo.png`"`r`nContent-Transfer-Encoding: base64`r`nContent-ID: <$($Announcement.Logo.ContentId)>`r`nContent-Disposition: inline; filename=`"logo.png`"`r`n`r`n$logo64`r`n--$outer--`r`n"
        }
        else { $eml = $head + "Content-Type: multipart/alternative; boundary=`"$edge`"`r`n`r`n" + $both }
        $path = Join-Path $folder ('Announcement-{0:D2}.eml' -f ($drafts.Count + 1))
        [System.IO.File]::WriteAllText($path, $eml, (New-Object System.Text.ASCIIEncoding))
        $drafts.Add($path)
    }
    return [pscustomobject]@{ Folder = $folder; Html = $htmlPath; RecipientsCsv = $csv; Drafts = $drafts.ToArray(); Count = $list.Count }
}

$script:NoticeLogo = $null

function Set-SmtpMigrationNoticeLogo {
    <#
    .SYNOPSIS
        Sets the logo shown at the top of the user notice, or removes it (no -Path). The file must
        be a PNG, as made by ConvertTo-SmtpMigrationNoticeLogo. It is shown at up to 240 x 80.
    #>
    param([string]$Path)
    if (-not $Path) { $script:NoticeLogo = $null; return }
    $bytes = [System.IO.File]::ReadAllBytes($Path)
    $png = @(137, 80, 78, 71, 13, 10, 26, 10)
    $isPng = ($bytes.Length -gt 33)
    for ($i = 0; $isPng -and $i -lt 8; $i++) { if ($bytes[$i] -ne $png[$i]) { $isPng = $false } }
    if (-not $isPng) { throw 'The logo must be a PNG picture.' }
    if ($bytes.Length -gt 400KB) { throw 'The logo file is too large for an email (over 400 KB).' }
    $w = ([int]$bytes[16] -shl 24) -bor ([int]$bytes[17] -shl 16) -bor ([int]$bytes[18] -shl 8) -bor [int]$bytes[19]
    $h = ([int]$bytes[20] -shl 24) -bor ([int]$bytes[21] -shl 16) -bor ([int]$bytes[22] -shl 8) -bor [int]$bytes[23]
    if ($w -lt 1 -or $h -lt 1) { throw 'The logo picture could not be read.' }
    $scale = [Math]::Min(1.0, [Math]::Min(240.0 / $w, 80.0 / $h))
    $script:NoticeLogo = @{
        Path = $Path; Bytes = $bytes; ContentId = 'notice-logo'
        Width = [Math]::Max(1, [int][Math]::Round($w * $scale)); Height = [Math]::Max(1, [int][Math]::Round($h * $scale))
    }
}

function Get-SmtpMigrationNoticeLogo {
    <#
    .SYNOPSIS
        The logo of the user notice (Path, ContentId, Width, Height, Base64, DataUri), or nothing.
    #>
    if (-not $script:NoticeLogo) { return $null }
    $b64 = [Convert]::ToBase64String($script:NoticeLogo.Bytes)
    return [pscustomobject]@{ Path = $script:NoticeLogo.Path; ContentId = $script:NoticeLogo.ContentId; Width = $script:NoticeLogo.Width; Height = $script:NoticeLogo.Height; Base64 = $b64; DataUri = "data:image/png;base64,$b64" }
}

function ConvertTo-SmtpMigrationNoticeLogo {
    <#
    .SYNOPSIS
        Turns a picture (PNG, JPG, GIF, BMP) into the PNG the notice uses: at most 480 x 160
        pixels, which is shown at up to 240 x 80 and stays sharp on high-resolution screens.
        Returns the path of the new file.
    #>
    param([Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][string]$OutFile)
    if ($Path -match '(?i)\.svgz?$') { throw 'SVG pictures do not show in Outlook and most mail programs. Save the logo as PNG or JPG and choose that file.' }
    Add-Type -AssemblyName PresentationCore, WindowsBase
    $in = $null; $out = $null
    try {
        try {
            $in = [System.IO.File]::OpenRead($Path)
            $decoder = [System.Windows.Media.Imaging.BitmapDecoder]::Create($in, [System.Windows.Media.Imaging.BitmapCreateOptions]::PreservePixelFormat, [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad)
            $frame = $decoder.Frames[0]
        }
        catch { throw "This file could not be read as a picture. Use a PNG or JPG. ($($_.Exception.Message))" }
        $scale = [Math]::Min(1.0, [Math]::Min(480.0 / $frame.PixelWidth, 160.0 / $frame.PixelHeight))
        $picture = $frame
        if ($scale -lt 1.0) { $picture = New-Object System.Windows.Media.Imaging.TransformedBitmap($frame, (New-Object System.Windows.Media.ScaleTransform($scale, $scale))) }
        $encoder = New-Object System.Windows.Media.Imaging.PngBitmapEncoder
        $encoder.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($picture))
        $folder = Split-Path -Parent $OutFile
        if ($folder -and -not (Test-Path -LiteralPath $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }
        $out = [System.IO.File]::Create($OutFile)
        $encoder.Save($out)
    }
    finally { if ($in) { $in.Dispose() }; if ($out) { $out.Dispose() } }
    return $OutFile
}

function Format-SmtpMigrationNoticeDate {
    <#
    .SYNOPSIS
        The wording for "when the change happens" from a chosen date, an optional time and an
        optional note, for example "Monday 14 December 2026 at 6:00 PM, after hours".
    #>
    param($Date, [switch]$IncludeTime, [string]$Note)
    $text = ''
    if ($null -ne $Date -and "$Date" -ne '') {
        $d = [datetime]$Date
        $text = $d.ToString('dddd d MMMM yyyy')
        if ($IncludeTime) { $text = "$text at $($d.ToString('t'))" }
    }
    $extra = ([string]$Note).Trim()
    if ($text -and $extra) { return "$text, $extra" }
    if ($extra) { return $extra }
    return $text
}

function Get-MigNoticeHtml {
    # The notice as an HTML email: tables and inline styles only, so it looks the same in
    # Outlook (desktop and web) and on phones. Every value is escaped.
    # -Announcement gives the general heads-up for everyone: no name, the domains instead of
    # one person's addresses, and its own list of points.
    param([string]$Name, [string]$Old, [string]$New, [string]$SignIn, [string]$ChangeDate, [string]$Organization, [string]$Help, [switch]$Announcement, [string[]]$Lines)
    $template = @'
<!DOCTYPE html>
<html lang="en">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8">
<meta http-equiv="X-UA-Compatible" content="IE=edge">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{{Title}}</title>
</head>
<body style="margin:0;padding:0;background-color:#eef1f6;">
<div style="display:none;max-height:0;overflow:hidden;font-size:1px;line-height:1px;color:#eef1f6;">{{Preheader}}</div>
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background-color:#eef1f6;">
<tr><td align="center" style="padding:24px 12px;">
<table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" style="width:600px;max-width:100%;background-color:#ffffff;border:1px solid #d9dee7;">
{{Logo}}<tr><td bgcolor="#14213d" style="background-color:#14213d;padding:22px 28px;font-family:'Segoe UI',Arial,sans-serif;">
<div style="font-size:12px;line-height:16px;letter-spacing:1px;text-transform:uppercase;color:#7fd6c8;font-weight:bold;">{{Header}}</div>
<div style="font-size:22px;line-height:28px;color:#ffffff;font-weight:bold;padding-top:4px;">{{Title}}</div>
</td></tr>
<tr><td style="padding:26px 28px 6px 28px;font-family:'Segoe UI',Arial,sans-serif;font-size:15px;line-height:22px;color:#1b2330;">
<!--TEST-->
<p style="margin:0 0 12px 0;">{{Greeting}}</p>
<p style="margin:0 0 18px 0;">{{Intro}}</p>
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
<tr><td style="padding:12px 16px;background-color:#f3f5f9;border:1px solid #d9dee7;font-family:'Segoe UI',Arial,sans-serif;">
<div style="font-size:11px;line-height:15px;letter-spacing:1px;text-transform:uppercase;color:#5b6577;font-weight:bold;">{{OldLabel}}</div>
<div style="font-size:16px;line-height:22px;color:#5b6577;word-break:break-all;">{{Old}}</div>
</td></tr>
<tr><td align="center" style="padding:4px 0;font-family:'Segoe UI',Arial,sans-serif;font-size:20px;line-height:22px;color:#0f8a7a;font-weight:bold;">&#8595;</td></tr>
<tr><td style="padding:12px 16px;background-color:#e6f6f3;border:1px solid #0f8a7a;font-family:'Segoe UI',Arial,sans-serif;">
<div style="font-size:11px;line-height:15px;letter-spacing:1px;text-transform:uppercase;color:#0b6b5f;font-weight:bold;">{{NewLabel}}</div>
<div style="font-size:18px;line-height:24px;color:#14213d;font-weight:bold;word-break:break-all;">{{New}}</div>
</td></tr>
</table>
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-top:16px;">
<tr><td width="4" bgcolor="#2f6fed" style="width:4px;background-color:#2f6fed;font-size:1px;line-height:1px;">&nbsp;</td>
<td style="padding:10px 14px;background-color:#eaf1fe;font-family:'Segoe UI',Arial,sans-serif;font-size:15px;line-height:22px;color:#1b2330;"><span style="font-weight:bold;">When:</span> {{Date}}</td></tr>
</table>
<p style="margin:22px 0 8px 0;font-size:16px;line-height:22px;font-weight:bold;color:#14213d;">What this means for you</p>
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="font-family:'Segoe UI',Arial,sans-serif;font-size:15px;line-height:22px;color:#1b2330;">
{{Points}}
</table>
</td></tr>
<tr><td style="padding:14px 28px 24px 28px;font-family:'Segoe UI',Arial,sans-serif;">
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
<tr><td style="border-top:1px solid #d9dee7;padding-top:14px;font-family:'Segoe UI',Arial,sans-serif;font-size:14px;line-height:20px;color:#5b6577;">
<span style="font-weight:bold;color:#1b2330;">Questions?</span> Contact {{Help}}.{{Signature}}
</td></tr>
</table>
</td></tr>
</table>
</td></tr>
</table>
</body>
</html>
'@
    $points = @(
        (Get-MigOldAddressPoint),
        'Replies and new messages you send will show your new address.',
        $SignIn,
        'Please update your email signature and business cards, and give your new address to outside contacts and any websites or vendors you use for work.',
        "Phones and tablets usually update on their own. If mail stops syncing, remove and re-add the account, or contact $Help."
    )
    if ($Lines) { $points = @($Lines) }
    $whenText = $(if ($ChangeDate) { "on $ChangeDate" } else { 'soon' })
    $rows = @($points | Where-Object { $_ } | ForEach-Object {
            '<tr><td width="22" valign="top" style="width:22px;padding:0 0 8px 0;color:#0f8a7a;font-weight:bold;">&#8226;</td><td valign="top" style="padding:0 0 8px 0;">' + (ConvertTo-MigHtmlText $_) + '</td></tr>'
        }) -join "`r`n"
    $signature = ''
    if ($Organization) { $signature = '<div style="padding-top:10px;color:#1b2330;font-weight:bold;">' + (ConvertTo-MigHtmlText $Organization) + '</div>' }
    # The organization's logo, on white above the heading. It travels inside the message
    # (cid:), so nothing is fetched from the internet when the mail is opened.
    $logoRow = ''
    if ($script:NoticeLogo) {
        $logoRow = '<tr><td bgcolor="#ffffff" style="background-color:#ffffff;padding:18px 28px 14px 28px;"><img src="cid:' + $script:NoticeLogo.ContentId + '" width="' + [int]$script:NoticeLogo.Width + '" height="' + [int]$script:NoticeLogo.Height + '" alt="' + (ConvertTo-MigHtmlText $(if ($Organization) { $Organization } else { 'Logo' })) + '" style="display:block;border:0;outline:none;"></td></tr>' + "`r`n"
    }
    $values = @{
        Logo      = $logoRow
        Header    = ConvertTo-MigHtmlText $(if ($Organization) { $Organization } else { 'IT notice' })
        Title     = $(if ($Announcement) { 'Our email addresses are changing' } else { 'Your email address is changing' })
        Preheader = ConvertTo-MigHtmlText $(if ($Announcement) { "Addresses ending in $Old will end in $New $whenText." } else { "Your new address is $New. Mail sent to your old address still reaches you." })
        Greeting  = $(if ($Announcement) { 'Hello,' } else { 'Hello ' + (ConvertTo-MigHtmlText $Name) + ',' })
        Intro     = ConvertTo-MigHtmlText $(if ($Announcement) { "Our email addresses are changing $whenText. Here is what to expect." } else { "Your email address is changing $whenText. Here is what changes and what stays the same." })
        OldLabel  = $(if ($Announcement) { 'Addresses ending in' } else { 'Current address' })
        NewLabel  = $(if ($Announcement) { 'Will end in' } else { 'New address' })
        Name      = ConvertTo-MigHtmlText $Name
        Old       = ConvertTo-MigHtmlText $Old
        New       = ConvertTo-MigHtmlText $New
        When      = ConvertTo-MigHtmlText $(if ($ChangeDate) { "on $ChangeDate" } else { 'soon' })
        Date      = ConvertTo-MigHtmlText $(if ($ChangeDate) { $ChangeDate } else { 'Soon. You do not need to do anything before then.' })
        Help      = ConvertTo-MigHtmlText $Help
        Points    = $rows
        Signature = $signature
    }
    # One pass over the template, so a value that happens to contain {{...}} is never expanded.
    $parts = [regex]::Split($template, '\{\{(\w+)\}\}')
    $out = New-Object System.Text.StringBuilder
    for ($i = 0; $i -lt $parts.Count; $i++) {
        if ($i % 2 -eq 1 -and $values.ContainsKey($parts[$i])) { [void]$out.Append([string]$values[$parts[$i]]) } else { [void]$out.Append($parts[$i]) }
    }
    return $out.ToString()
}

function Export-SmtpMigrationUserNotice {
    <#
    .SYNOPSIS
        Writes the user notices for a run: one filled-in notice per person (a combined
        User-Notices-Filled.txt, plus User-Notices\<name>.txt and .eml drafts ready to send),
        the list as CSV for a mail merge, and the template. Each .eml carries the designed
        HTML notice and a plain-text version; the same HTML is saved beside it as .html.
    .PARAMETER Rows
        Preflight plan rows (READY = upcoming change) or apply results (SUCCESS = completed change).
    #>
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Rows,
        [Parameter(Mandatory = $true)][string]$OutputFolder,
        [string]$ChangeDate,
        [string]$Organization,
        [string]$Contact
    )

    if (-not (Test-Path -LiteralPath $OutputFolder)) { New-Item -ItemType Directory -Path $OutputFolder -Force | Out-Null }
    $list = @(Get-SmtpMigrationUserNoticeList -Rows $Rows -ChangeDate $ChangeDate)

    $csv = Join-Path $OutputFolder 'User-Notice-List.csv'
    Write-MigCsv -Rows $list -Path $csv

    $template = Get-SmtpMigrationUserNoticeText -ChangeDate $ChangeDate -Organization $Organization -Contact $Contact
    $txt = Join-Path $OutputFolder 'User-Notice-Template.txt'
    Set-Content -LiteralPath $txt -Value ("Subject: $($template.Subject)`r`n`r`n$($template.Body)`r`n`r`n(Merge fields in braces come from User-Notice-List.csv.)") -Encoding UTF8

    # One ready-to-send notice per person, every field filled in.
    $each = Join-Path $OutputFolder 'User-Notices'
    if ($list.Count -gt 0 -and -not (Test-Path -LiteralPath $each)) { New-Item -ItemType Directory -Path $each -Force | Out-Null }
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $rule = '=' * 70
    $all = New-Object System.Text.StringBuilder
    $used = @{}
    foreach ($person in $list) {
        $n = Get-SmtpMigrationUserNoticeText -Person $person -ChangeDate $ChangeDate -Organization $Organization -Contact $Contact
        [void]$all.AppendLine($rule)
        [void]$all.AppendLine("To: $($n.To)")
        [void]$all.AppendLine("Subject: $($n.Subject)")
        [void]$all.AppendLine('')
        [void]$all.AppendLine($n.Body)
        [void]$all.AppendLine('')

        $base = ([string]$person.CurrentAddress) -replace '[^A-Za-z0-9._@-]', '_'
        if (-not $base) { $base = 'notice' }
        $k = $base.ToLowerInvariant(); $i = 1
        while ($used.ContainsKey($k)) { $i++; $k = ("$base-$i").ToLowerInvariant() }
        $used[$k] = $true
        if ($i -gt 1) { $base = "$base-$i" }
        [System.IO.File]::WriteAllText((Join-Path $each "$base.txt"), "To: $($n.To)`r`nSubject: $($n.Subject)`r`n`r`n$($n.Body)`r`n", $utf8)
        # An .eml with X-Unsent opens in Outlook as a draft, ready to review and send.
        $subject64 = [Convert]::ToBase64String($utf8.GetBytes([string]$n.Subject))
        $body64 = [Convert]::ToBase64String($utf8.GetBytes([string]$n.Body), 'InsertLineBreaks')
        $to = ([string]$n.To) -replace '[\r\n]', ''
        $html64 = [Convert]::ToBase64String($utf8.GetBytes([string]$n.Html), 'InsertLineBreaks')
        # Designed HTML with a plain-text version for mail programs that do not show HTML.
        $edge = '=_SmtpMigrationNotice_' + [Guid]::NewGuid().ToString('N')
        $both = "--$edge`r`nContent-Type: text/plain; charset=utf-8`r`nContent-Transfer-Encoding: base64`r`n`r`n$body64`r`n" +
            "--$edge`r`nContent-Type: text/html; charset=utf-8`r`nContent-Transfer-Encoding: base64`r`n`r`n$html64`r`n--$edge--`r`n"
        $head = "To: $to`r`nSubject: =?utf-8?B?${subject64}?=`r`nX-Unsent: 1`r`nMIME-Version: 1.0`r`n"
        $page = [string]$n.Html
        if ($n.Logo) {
            # The logo rides inside the message, referenced by the HTML as cid:.
            $outer = '=_SmtpMigrationNoticeRel_' + [Guid]::NewGuid().ToString('N')
            $logo64 = [Convert]::ToBase64String([Convert]::FromBase64String([string]$n.Logo.Base64), 'InsertLineBreaks')
            $eml = $head + "Content-Type: multipart/related; boundary=`"$outer`"; type=`"multipart/alternative`"`r`n`r`n" +
                "--$outer`r`nContent-Type: multipart/alternative; boundary=`"$edge`"`r`n`r`n" + $both +
                "--$outer`r`nContent-Type: image/png; name=`"logo.png`"`r`nContent-Transfer-Encoding: base64`r`nContent-ID: <$($n.Logo.ContentId)>`r`nContent-Disposition: inline; filename=`"logo.png`"`r`n`r`n$logo64`r`n--$outer--`r`n"
            # The .html beside it stands alone, so it carries the picture itself.
            $page = $page.Replace("cid:$($n.Logo.ContentId)", [string]$n.Logo.DataUri)
        }
        else { $eml = $head + "Content-Type: multipart/alternative; boundary=`"$edge`"`r`n`r`n" + $both }
        [System.IO.File]::WriteAllText((Join-Path $each "$base.html"), $page, $utf8)
        [System.IO.File]::WriteAllText((Join-Path $each "$base.eml"), $eml, (New-Object System.Text.ASCIIEncoding))
    }
    if ($list.Count -eq 0) { [void]$all.AppendLine('No accounts are marked to change, so there is nobody to notify.') }
    $filled = Join-Path $OutputFolder 'User-Notices-Filled.txt'
    [System.IO.File]::WriteAllText($filled, $all.ToString(), (New-Object System.Text.UTF8Encoding($true)))

    return [pscustomobject]@{ ListCsv = $csv; Template = $txt; Filled = $filled; Folder = $(if ($list.Count) { $each } else { '' }); Count = $list.Count }
}

function New-SmtpMigrationOutlookDrafts {
    <#
    .SYNOPSIS
        Puts one filled-in notice per person in the Drafts folder of the Outlook on this computer.
        Nothing is sent: a person reviews the drafts and sends them from Outlook.
    .OUTPUTS
        One row per person: Name, To, Result (DRAFT or FAILED), Error.
    #>
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Rows,
        [string]$ChangeDate,
        [string]$Organization,
        [string]$Contact,
        [scriptblock]$OnProgress
    )
    $list = @(Get-SmtpMigrationUserNoticeList -Rows $Rows -ChangeDate $ChangeDate)
    if ($list.Count -eq 0) { return }
    $outlook = $null
    try { $outlook = New-Object -ComObject Outlook.Application -ErrorAction Stop }
    catch { throw "Outlook drafts need the classic Outlook desktop app on this computer, and it could not be started ($($_.Exception.Message)). Use the .eml files in the User-Notices folder instead: each one opens as a draft." }
    $index = 0
    foreach ($person in $list) {
        $index++
        $n = Get-SmtpMigrationUserNoticeText -Person $person -ChangeDate $ChangeDate -Organization $Organization -Contact $Contact
        if ($OnProgress) { & $OnProgress $index $list.Count "Draft for $($person.Name)" }
        $result = 'DRAFT'; $problem = ''
        try {
            $mail = $outlook.CreateItem(0)
            $mail.To = [string]$n.To
            $mail.Subject = [string]$n.Subject
            # Outlook writes the plain-text version itself from the HTML.
            try {
                if ($n.Logo) {
                    # Attached and marked with the id the HTML refers to, so Outlook shows it in place.
                    $picture = $mail.Attachments.Add([string]$n.Logo.Path)
                    $picture.PropertyAccessor.SetProperty('http://schemas.microsoft.com/mapi/proptag/0x3712001F', [string]$n.Logo.ContentId)
                }
                $mail.HTMLBody = [string]$n.Html
            }
            catch { $mail.Body = [string]$n.Body }
            $mail.Save()
        }
        catch { $result = 'FAILED'; $problem = $_.Exception.Message }
        [pscustomobject]@{ Status = $(if ($result -eq 'DRAFT') { 'OK' } else { 'ERROR' }); Result = $result; Name = $person.Name; To = $n.To; Error = $problem }
    }
}

function Invoke-SmtpMigrationDeltaSync {
    <#
    .SYNOPSIS
        Starts an Entra Connect delta sync, locally or on the named sync server (needs PowerShell remoting there).
    #>
    [CmdletBinding()]
    param(
        [string]$SyncServer,
        [System.Management.Automation.PSCredential]$Credential
    )

    $local = [string]::IsNullOrWhiteSpace($SyncServer) -or
             $SyncServer -ieq $env:COMPUTERNAME -or
             $SyncServer -ieq 'localhost' -or
             ($SyncServer -split '\.')[0] -ieq $env:COMPUTERNAME

    $script = {
        Import-Module ADSync -ErrorAction Stop
        $r = Start-ADSyncSyncCycle -PolicyType Delta -ErrorAction Stop
        [string]$r.Result
    }

    if ($local) {
        if (-not (Get-Module -ListAvailable -Name ADSync)) {
            throw 'Entra Connect (ADSync) is not installed on this computer. Enter the name of your Entra Connect sync server.'
        }
        $result = & $script
    }
    else {
        $splat = @{ ComputerName = $SyncServer.Trim(); ScriptBlock = $script; ErrorAction = 'Stop' }
        if ($Credential) { $splat['Credential'] = $Credential }
        try { $result = Invoke-Command @splat }
        catch { throw "Could not start a sync on '$SyncServer': $($_.Exception.Message) (PowerShell remoting must be enabled on that server and your account must be an administrator there.)" }
    }

    return [pscustomobject]@{ Server = $(if ($local) { $env:COMPUTERNAME } else { $SyncServer }); Result = [string]$result }
}

# -----------------------------------------------------------------------------
# Past runs: delete the folders of runs that are no longer needed (files only)
# -----------------------------------------------------------------------------

function Remove-SmtpMigrationRun {
    <#
    .SYNOPSIS
        Deletes past runs: folders directly under the reports folder that hold a
        PreChange-Backup.json. Nothing in a directory is touched, but a deleted run can no
        longer be undone, because its backup goes with it. The folder goes to the Windows
        Recycle Bin unless -Permanent is given. Anything that is not such a folder is refused.
    .OUTPUTS
        One row per name: Folder, Removed, Error.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Root,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$Folder,
        [switch]$Permanent
    )
    $rootFull = [System.IO.Path]::GetFullPath($Root).TrimEnd('\')
    foreach ($name in @($Folder)) {
        $row = [pscustomobject]@{ Folder = [string]$name; Removed = $false; Error = '' }
        try {
            if (-not $name -or $name -match '[\\/:*?"<>|]' -or $name -match '^\.+$') { throw 'This is not the name of a run folder.' }
            $path = Join-Path $rootFull $name
            $item = Get-Item -LiteralPath $path -Force -ErrorAction Stop
            if (-not $item.PSIsContainer) { throw 'This is not a folder.' }
            if ($item.Attributes -band [System.IO.FileAttributes]::ReparsePoint) { throw 'This folder is a link to somewhere else, so it was left alone.' }
            if (-not (Test-Path -LiteralPath (Join-Path $path 'PreChange-Backup.json'))) { throw 'There is no backup file in this folder, so it is not a run.' }
            if ($Permanent) { Remove-Item -LiteralPath $path -Recurse -Force -ErrorAction Stop }
            else {
                Add-Type -AssemblyName Microsoft.VisualBasic
                [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteDirectory($path, [Microsoft.VisualBasic.FileIO.UIOption]::OnlyErrorDialogs, [Microsoft.VisualBasic.FileIO.RecycleOption]::SendToRecycleBin)
            }
            if (Test-Path -LiteralPath $path) { throw 'The folder is still there.' }
            $row.Removed = $true
        }
        catch { $row.Error = $_.Exception.Message }
        $row
    }
}

Export-ModuleMember -Function @(
    'ConvertTo-SmtpMigrationDomain',
    'Connect-SmtpMigrationDirectory',
    'Connect-SmtpMigrationExchangeOnline',
    'Disconnect-SmtpMigrationExchangeOnline',
    'Get-SmtpMigrationCloudPrerequisites',
    'Install-SmtpMigrationExchangeModule',
    'Connect-SmtpMigrationFakeDirectory',
    'Connect-SmtpMigrationFakeCloud',
    'Get-SmtpMigrationConnection',
    'New-SmtpMigrationFakeObject',
    'Add-SmtpMigrationFakeObject',
    'Get-SmtpMigrationFakeObject',
    'Set-SmtpMigrationFakeFailure',
    'Set-SmtpMigrationFakeObjectValue',
    'Find-SmtpMigrationCandidates',
    'Import-SmtpMigrationTargets',
    'Resolve-SmtpMigrationTarget',
    'Invoke-SmtpMigrationPreflight',
    'Get-SmtpMigrationSummary',
    'New-SmtpMigrationOutputFolder',
    'Save-SmtpMigrationPreflight',
    'Invoke-SmtpMigrationApply',
    'Save-SmtpMigrationResults',
    'Get-SmtpMigrationRollbackPlan',
    'Invoke-SmtpMigrationRollback',
    'Set-SmtpMigrationPlanInclusion',
    'Limit-SmtpMigrationPlan',
    'Export-SmtpMigrationBatches',
    'Get-SmtpMigrationReviewWorkbook', 'Import-SmtpMigrationReviewWorkbook',
    'Export-SmtpMigrationUserNotice',
    'Get-SmtpMigrationUserNoticeList',
    'New-SmtpMigrationOutlookDrafts',
    'Get-SmtpMigrationMailSender', 'Install-SmtpMigrationMailModule', 'Connect-SmtpMigrationMailSender', 'Disconnect-SmtpMigrationMailSender',
    'Get-SmtpMigrationFakeSentMail', 'Get-SmtpMigrationNoticeSendLog', 'Send-SmtpMigrationNoticeTest', 'Send-SmtpMigrationUserNotices',
    'Get-SmtpMigrationUserNoticeText', 'Format-SmtpMigrationNoticeDate', 'Format-SmtpMigrationTimeLeft', 'Get-SmtpMigrationRunHistory', 'Remove-SmtpMigrationRun', 'Format-SmtpMigrationOldAddressNote', 'Set-SmtpMigrationNoticeOldAddressNote', 'Get-SmtpMigrationNoticeOldAddressNote', 'Get-SmtpMigrationAnnouncementText', 'ConvertTo-SmtpMigrationAddressList', 'Export-SmtpMigrationAnnouncement', 'Send-SmtpMigrationAnnouncement', 'Send-SmtpMigrationAnnouncementTest',
    'Set-SmtpMigrationNoticeLogo', 'Get-SmtpMigrationNoticeLogo', 'ConvertTo-SmtpMigrationNoticeLogo',
    'Save-SmtpMigrationBatchSet', 'Get-SmtpMigrationBatchSettings', 'Get-SmtpMigrationBatchSets', 'Get-SmtpMigrationBatches', 'Get-SmtpMigrationBatchProgress', 'Set-SmtpMigrationBatchMark', 'Add-SmtpMigrationBatchRun', 'New-SmtpMigrationBatchRetry', 'Remove-SmtpMigrationBatchFile',
    'Get-SmtpMigrationDomainSignIn', 'Get-SmtpMigrationSignInWarnings', 'Test-SmtpMigrationCloudSync',
    'Invoke-SmtpMigrationDeltaSync',
    'Connect-SmtpMigrationExchangeServer',
    'Disconnect-SmtpMigrationExchangeServer',
    'Get-SmtpMigrationExchangeServerConnection',
    'Get-SmtpMigrationAdMailReport',
    'Get-SmtpMigrationAdGroupMemberReport',
    'Find-SmtpMigrationAccountsByName',
    'Get-SmtpMigrationMailboxReport',
    'Get-SmtpMigrationGroupReport',
    'Get-SmtpMigrationDelegationReport',
    'Get-SmtpMigrationEnvironmentReport',
    'Get-SmtpMigrationSyncStatusReport',
    'Get-SmtpMigrationMailboxMoveReport',
    'Export-SmtpMigrationReport',
    'Get-SmtpMigrationMailboxTypePlan',
    'Invoke-SmtpMigrationMailboxTypeChange',
    'Get-SmtpMigrationMovesNeedingApproval',
    'Approve-SmtpMigrationSkippedItems',
    'Get-SmtpMigrationOrganizationalUnits',
    'Find-SmtpMigrationGroups',
    'Get-SmtpMigrationDomainInfo',
    'Test-SmtpMigrationUpnSuffixWritable',
    'Add-SmtpMigrationUpnSuffix',
    'Get-SmtpMigrationFixGuidance',
    'Get-SmtpMigrationFixCandidates',
    'Test-SmtpMigrationNewAddress', 'Add-SmtpMigrationAddressChoices', 'Set-SmtpMigrationAddressChoice', 'Get-SmtpMigrationAddressChoiceMap', 'Get-SmtpMigrationOwnerFixPlan', 'Invoke-SmtpMigrationOwnerFix', 'Add-SmtpMigrationFakeGroupMember',
    'Get-SmtpMigrationReconciliation',
    'Set-SmtpMigrationFakeCloudView',
    'Get-SmtpMigrationReportColumns',
    'Select-SmtpMigrationReportRows',
    'Export-SmtpMigrationCustomReport', 'Get-SmtpMigrationReportColumnLabel', 'Get-SmtpMigrationBannerHtml', 'Get-SmtpMigrationBannerColors', 'Get-SmtpMigrationBannerPalette', 'Get-SmtpMigrationBannerSettings', 'Get-SmtpMigrationBannerRule', 'Set-SmtpMigrationBannerRule', 'Remove-SmtpMigrationBannerRule', 'Get-SmtpMigrationBannerBackups', 'Restore-SmtpMigrationBannerRule',
    'Find-SmtpMigrationSyncServer',
    'Get-MigSyncServerFromDescription',
    # Pure helpers exported for testing and scripting
    'New-MigProxyAddressSet',
    'Get-MigNewDomainAddresses',
    'Get-MigDomainAddresses',
    'Get-MigPrimarySmtp',
    'Get-MigProposedUpn',
    'Get-MigLdapFilter',
    'Test-MigUpnSuffixText',
    'Get-MigOuSortKey',
    'Get-MigRoutingProposal',
    'Get-MigNameLookupFilter',
    'ConvertTo-MigSizeMB',
    'ConvertFrom-MigLargeInteger',
    'Split-MigAddress'
)
