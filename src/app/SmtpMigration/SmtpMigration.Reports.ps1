# Reports and mailbox tools for the SmtpMigration module (dot-sourced by SmtpMigration.psm1).
#
#   * Read-only reports for planning a migration: AD mail accounts and group members,
#     "find usernames from names", Exchange Online / Exchange Server mailboxes, groups,
#     delegations, environment + readiness checks, directory sync status, mailbox moves.
#   * Mailbox type conversion (regular <-> shared) with preview, backup, APPLY and undo.
#   * Approving mailbox moves stuck in "NeedsApproval" (typed APPROVE confirmation).
#
# Exchange commands run through Invoke-MigExCmd, so the same report works against
# Exchange Online (EXO) or an on-premises Exchange 2013-2019 / SE server (OnPrem),
# and against the in-memory demo store.

$script:OnPrem = @{
    Connected    = $false
    Server       = $null
    Session      = $null
    Prefix       = 'OnPrem'
    Organization = $null
}

$script:ReportNames = @('AdMailAccounts', 'AdGroupMembers', 'NameLookup', 'Mailboxes', 'Groups', 'Delegations', 'Environment', 'SyncStatus', 'MailboxMoves')

# =============================================================================
# Exchange command layer
# =============================================================================

function Connect-SmtpMigrationExchangeServer {
    <#
    .SYNOPSIS
        Connects to an on-premises Exchange server (2013, 2016, 2019 or Subscription Edition)
        over remote PowerShell. Nothing needs to be installed on this computer.
    .PARAMETER Server
        The Exchange server's full name, for example exch01.corp.local.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Server,
        [System.Management.Automation.PSCredential]$Credential,
        [switch]$UseSsl
    )
    if ($script:Fake) { throw 'Connecting to an Exchange server is not available in demo mode.' }
    $Server = $Server.Trim()
    if (-not $Server) { throw 'Type the Exchange server name (for example exch01.corp.local).' }

    Disconnect-SmtpMigrationExchangeServer
    $scheme = $(if ($UseSsl) { 'https' } else { 'http' })
    $uri = "${scheme}://$Server/PowerShell/"
    $params = @{ ConfigurationName = 'Microsoft.Exchange'; ConnectionUri = $uri; Authentication = 'Kerberos'; ErrorAction = 'Stop' }
    if ($Credential) { $params['Credential'] = $Credential }

    try { $session = New-PSSession @params }
    catch {
        throw "Could not connect to the Exchange server at $uri ($($_.Exception.Message)). Use the server's full name and an account in the 'Organization Management' (or 'View-Only Organization Management') group."
    }

    try {
        $null = Import-PSSession -Session $session -Prefix $script:OnPrem.Prefix -DisableNameChecking -AllowClobber -ErrorAction Stop
    }
    catch {
        Remove-PSSession -Session $session -ErrorAction SilentlyContinue
        throw "Connected to $Server but could not load the Exchange commands: $($_.Exception.Message)"
    }

    $script:OnPrem.Connected = $true
    $script:OnPrem.Server = $Server
    $script:OnPrem.Session = $session
    $org = ''
    try { $org = [string](Get-MigProp (@(Invoke-MigExCmd -Source OnPrem -Name 'Get-OrganizationConfig')[0]) 'Name') } catch { }
    $script:OnPrem.Organization = $org

    return [pscustomobject]@{ Server = $Server; Organization = $org }
}

function Disconnect-SmtpMigrationExchangeServer {
    if ($script:OnPrem.Session) { Remove-PSSession -Session $script:OnPrem.Session -ErrorAction SilentlyContinue }
    $script:OnPrem.Connected = $false
    $script:OnPrem.Server = $null
    $script:OnPrem.Session = $null
    $script:OnPrem.Organization = $null
}

function Get-SmtpMigrationExchangeServerConnection {
    return [pscustomobject]@{ Connected = [bool]$script:OnPrem.Connected; Server = $script:OnPrem.Server; Organization = $script:OnPrem.Organization }
}

function Assert-MigExchange {
    param([Parameter(Mandatory = $true)][ValidateSet('EXO', 'OnPrem')][string]$Source)
    if ($Source -eq 'EXO' -and -not $script:Cloud.Connected) { throw 'Connect to Exchange Online first (Step 1).' }
    if ($Source -eq 'OnPrem') {
        if ($script:Fake) { throw 'Exchange server reports are not available in demo mode. Choose Exchange Online (connect the demo Exchange Online first).' }
        if (-not $script:OnPrem.Connected) { throw 'Connect to the Exchange server first.' }
    }
}

function Get-MigExCommandName {
    param([string]$Source, [string]$Name)
    if ($Source -eq 'EXO') { return $Name }
    $parts = $Name.Split('-', 2)
    return "$($parts[0])-$($script:OnPrem.Prefix)$($parts[1])"
}

function Test-MigExCommand {
    param([Parameter(Mandatory = $true)][string]$Source, [Parameter(Mandatory = $true)][string]$Name)
    if ($script:Fake) { return $true }
    return [bool](Get-Command -Name (Get-MigExCommandName -Source $Source -Name $Name) -ErrorAction SilentlyContinue)
}

function Invoke-MigExCmd {
    # Runs one Exchange command against Exchange Online or the Exchange server and emits its output.
    param(
        [Parameter(Mandatory = $true)][ValidateSet('EXO', 'OnPrem')][string]$Source,
        [Parameter(Mandatory = $true)][string]$Name,
        [hashtable]$Parameters = @{}
    )
    Assert-MigExchange -Source $Source

    if ($script:Fake) {
        Invoke-MigFakeExCmd -Name $Name -Parameters $Parameters
        return
    }

    $commandName = Get-MigExCommandName -Source $Source -Name $Name
    $command = Get-Command -Name $commandName -ErrorAction SilentlyContinue
    if (-not $command) { throw "The Exchange command $Name is not available. Your admin role may not include it." }
    $splat = @{}
    foreach ($k in $Parameters.Keys) { $splat[$k] = $Parameters[$k] }
    $splat['ErrorAction'] = 'Stop'
    # The app has no console, so a hidden "Are you sure?" prompt would hang it. Every change
    # has already been confirmed in the window.
    if ($Name -like 'Set-*' -and $command.Parameters -and $command.Parameters.ContainsKey('Confirm')) { $splat['Confirm'] = $false }
    & $command @splat
}

# =============================================================================
# Demo implementation of the Exchange commands the reports and tools use
# =============================================================================

function ConvertTo-MigFakeMailbox {
    param($Object)
    return [pscustomobject]@{
        Guid                          = $Object.ObjectGUID
        Name                          = $Object.Name
        DisplayName                   = $Object.Name
        Alias                         = $Object.sAMAccountName
        PrimarySmtpAddress            = $Object.mail
        UserPrincipalName             = $(if (Get-MigString $Object 'UserPrincipalName') { $Object.UserPrincipalName } else { $Object.mail })
        RecipientTypeDetails          = $Object.RecipientTypeDetails
        EmailAddresses                = [string[]]@(Get-MigProxyList -AdObject $Object)
        IsDirSynced                   = [bool]$Object.IsDirSynced
        LitigationHoldEnabled         = $false
        ArchiveStatus                 = 'None'
        ForwardingSmtpAddress         = $null
        ForwardingAddress             = $null
        DeliverToMailboxAndForward    = $false
        HiddenFromAddressListsEnabled = $false
        GrantSendOnBehalfTo           = @()
        ManagedBy                     = @()
        RequireSenderAuthenticationEnabled = $true
        Database                      = $null
        DistinguishedName             = $Object.DistinguishedName
        WhenCreated                   = (Get-Date).Date.AddYears(-2)
    }
}

function Find-MigFakeRecipient {
    param([string]$Identity, [string[]]$Types)
    foreach ($o in @(Get-MigFakeObjects -Directory EXO)) {
        if ($Types -and -not ($Types -contains $o.RecipientTypeDetails)) { continue }
        if (-not $Identity) { $o; continue }
        $hit = ($o.ObjectGUID -eq $Identity) -or ((Get-MigString $o 'sAMAccountName') -ieq $Identity) -or ((Get-MigString $o 'Name') -ieq $Identity) -or
               (@(Get-MigProxyList -AdObject $o) -icontains "smtp:$Identity")
        if ($hit) { $o }
    }
}

function Invoke-MigFakeExCmd {
    param([string]$Name, [hashtable]$Parameters)
    $identity = $(if ($Parameters.ContainsKey('Identity')) { [string]$Parameters['Identity'] } else { '' })
    $mailboxTypes = @('UserMailbox', 'SharedMailbox', 'RoomMailbox', 'EquipmentMailbox')
    $groupTypes = @('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup', 'MailNonUniversalGroup')

    switch ($Name) {
        'Get-Mailbox' {
            $found = @(Find-MigFakeRecipient -Identity $identity -Types $mailboxTypes)
            if ($identity -and $found.Count -eq 0) { throw "The operation couldn't be performed because object '$identity' couldn't be found." }
            foreach ($o in $found) { ConvertTo-MigFakeMailbox -Object $o }
        }
        'Get-MailboxStatistics' {
            [pscustomobject]@{ DisplayName = $identity; TotalItemSize = '1.5 GB (1,610,612,736 bytes)'; ItemCount = 1200; LastLogonTime = (Get-Date).Date.AddDays(-3) }
        }
        'Set-Mailbox' {
            $found = @(Find-MigFakeRecipient -Identity $identity -Types $mailboxTypes)
            if ($found.Count -ne 1) { throw "The operation couldn't be performed because object '$identity' couldn't be found." }
            if ($Parameters.ContainsKey('Type')) {
                Test-MigFakeFailure -ObjectGUID $found[0].ObjectGUID -Stage Type
                $store = Get-MigFakeStoreObject -ObjectGUID $found[0].ObjectGUID
                $store.RecipientTypeDetails = $(if ([string]$Parameters['Type'] -eq 'Shared') { 'SharedMailbox' } else { 'UserMailbox' })
                $script:Fake.WriteCount++
            }
        }
        'Get-EXORecipient' {
            $found = @(Find-MigFakeRecipient -Identity $identity)
            if ($identity -and $found.Count -eq 0) { throw "The operation couldn't be performed because object '$identity' couldn't be found." }
            foreach ($o in $found) { ConvertTo-MigFakeMailbox -Object $o }
        }
        'Get-DistributionGroup' { foreach ($o in @(Find-MigFakeRecipient -Identity $identity -Types $groupTypes)) { ConvertTo-MigFakeMailbox -Object $o } }
        'Get-UnifiedGroup' { foreach ($o in @(Find-MigFakeRecipient -Identity $identity -Types @('GroupMailbox'))) { ConvertTo-MigFakeMailbox -Object $o } }
        'Get-AcceptedDomain' {
            $first = $true
            foreach ($d in @($script:Cloud.AcceptedDomains)) {
                [pscustomobject]@{ Name = $d; DomainName = $d; DomainType = 'Authoritative'; Default = $first }
                $first = $false
            }
        }
        'Get-OrganizationConfig' { [pscustomobject]@{ Name = 'demo-tenant'; DisplayName = 'Demo tenant' } }
        default { }
    }
}

# =============================================================================
# Formatting helpers
# =============================================================================

function ConvertTo-MigText {
    param($Value)
    if ($null -eq $Value) { return '' }
    if ($Value -is [string]) { return $Value }
    if ($Value -is [System.Collections.IEnumerable]) { return (@($Value | ForEach-Object { [string]$_ }) -join '; ') }
    return [string]$Value
}

function Get-MigFieldText {
    param($InputObject, [string]$Name)
    return (ConvertTo-MigText (Get-MigProp $InputObject $Name))
}

function ConvertTo-MigSizeMB {
    # "1.5 GB (1,610,612,736 bytes)" -> 1536.0 ; works for live and deserialized sizes.
    param($Size)
    if ($null -eq $Size) { return '' }
    $text = [string]$Size
    if ($text -match '\(([\d,\.\s]+) bytes\)') {
        $bytes = [double]($Matches[1] -replace '[^\d]', '')
        return [Math]::Round($bytes / 1MB, 1)
    }
    return ''
}

function Get-MigSmtpList {
    # Emits the SMTP addresses (without prefix) of an Exchange EmailAddresses value.
    param($EmailAddresses, [switch]$SecondaryOnly)
    foreach ($a in @($EmailAddresses)) {
        $t = [string]$a
        if ($t -imatch '^smtp:') {
            if ($SecondaryOnly -and $t -cmatch '^SMTP:') { continue }
            $t.Substring(5)
        }
    }
}

function Get-MigOuFromDn {
    param([string]$DistinguishedName)
    if (-not $DistinguishedName) { return '' }
    $i = $DistinguishedName.IndexOf(',')
    # Skip escaped commas in the object's own name.
    while ($i -gt 0 -and $DistinguishedName[$i - 1] -eq '\') { $i = $DistinguishedName.IndexOf(',', $i + 1) }
    if ($i -lt 0) { return '' }
    return $DistinguishedName.Substring($i + 1)
}

# =============================================================================
# Active Directory reports
# =============================================================================

$script:AdReportProperties = @('displayName', 'userAccountControl', 'lastLogonTimestamp', 'whenCreated', 'givenName', 'sn')

function Get-MigAdReportObjects {
    param([Parameter(Mandatory = $true)][string]$Filter, [string]$SearchBase)
    if ($script:Fake) {
        foreach ($o in @(Get-MigFakeObjects -Directory AD)) {
            $copy = Copy-MigFakeObject -InputObject $o
            $copy | Add-Member -NotePropertyName Extra -NotePropertyValue @{} -Force
            $copy
        }
        return
    }
    Invoke-MigLdapSearch -Filter $Filter -SearchBase $SearchBase -ExtraProperties $script:AdReportProperties
}

function Get-MigAdExtra {
    param($Object, [string]$Name)
    $extra = Get-MigProp $Object 'Extra'
    if ($null -eq $extra -or -not $extra.ContainsKey($Name.ToLowerInvariant())) { return $null }
    return $extra[$Name.ToLowerInvariant()]
}

function ConvertTo-MigAdReportRow {
    param($Object, [string]$OldDomain)
    $proxies = @(Get-MigProxyList -AdObject $Object)
    $primary = @(Get-MigPrimarySmtp -ProxyAddresses $proxies | ForEach-Object { $_.Substring(5) })
    $secondary = @($proxies | Where-Object { $_ -cmatch '^smtp:' } | ForEach-Object { $_.Substring(5) })
    $other = @($proxies | Where-Object { $_ -inotmatch '^smtp:' })
    $class = Get-MigString $Object 'ObjectClass'

    $enabled = ''
    $uac = Get-MigAdExtra $Object 'userAccountControl'
    if ($class -eq 'user' -and $null -ne $uac) { $enabled = $(if (([int64]$uac -band 2) -eq 0) { 'Yes' } else { 'No' }) }

    $lastLogon = ''
    $ll = Get-MigAdExtra $Object 'lastLogonTimestamp'
    if ($null -ne $ll) { $n = ConvertFrom-MigLargeInteger -Value $ll; if ($n -and $n -gt 0) { $lastLogon = [DateTime]::FromFileTime($n).ToString('yyyy-MM-dd') } }
    $created = Get-MigAdExtra $Object 'whenCreated'

    $oldUse = ''
    if ($OldDomain) {
        $uses = New-Object System.Collections.Generic.List[string]
        $suffix = '@' + $OldDomain
        if (@($primary | Where-Object { $_.EndsWith($suffix, [StringComparison]::OrdinalIgnoreCase) }).Count -gt 0) { $uses.Add('Main address') }
        if (@($secondary | Where-Object { $_.EndsWith($suffix, [StringComparison]::OrdinalIgnoreCase) }).Count -gt 0) { $uses.Add('Alias') }
        if ((Get-MigString $Object 'UserPrincipalName').EndsWith($suffix, [StringComparison]::OrdinalIgnoreCase)) { $uses.Add('Sign-in name') }
        $oldUse = $uses -join ', '
    }

    $exchangeType = Get-MigString $Object 'RecipientTypeDetails'
    return [pscustomobject]@{
        ObjectType          = $(if ($class) { (Get-Culture).TextInfo.ToTitleCase($class) } else { '' })
        Name                = Get-MigString $Object 'Name'
        DisplayName         = ConvertTo-MigText (Get-MigAdExtra $Object 'displayName')
        SamAccountName      = Get-MigString $Object 'sAMAccountName'
        Enabled             = $enabled
        PrimarySMTP         = $primary -join '; '
        Mail                = Get-MigString $Object 'mail'
        UserPrincipalName   = Get-MigString $Object 'UserPrincipalName'
        Aliases             = $secondary -join '; '
        OtherAddresses      = $other -join '; '
        OldDomainUsedFor    = $oldUse
        TargetAddress       = Get-MigString $Object 'targetAddress'
        ExchangeType        = $exchangeType
        OnPremMailbox       = $(if (Get-MigString $Object 'HomeMDB') { 'Yes' } else { '' })
        AddressPolicy       = $(if ($exchangeType) { $(if ([bool](Get-MigProp $Object 'AddressPolicyEnabled')) { 'On' } else { 'Off' }) } else { '' })
        LastLogon           = $lastLogon
        WhenCreated         = $(if ($created) { ([DateTime]$created).ToString('yyyy-MM-dd') } else { '' })
        OU                  = Get-MigOuFromDn -DistinguishedName (Get-MigString $Object 'DistinguishedName')
        ObjectGUID          = Get-MigString $Object 'ObjectGUID'
    }
}

function Get-SmtpMigrationAdMailReport {
    <#
    .SYNOPSIS
        Every mail-enabled user, group and contact in AD (or one OU), with addresses, sign-in name,
        targetAddress, Exchange type and whether the old domain is still used. Read-only.
    #>
    param([string]$OldDomain, [string]$SearchBase, [scriptblock]$OnProgress)
    Assert-MigConnected -Directory AD
    if ($OldDomain) { $OldDomain = ConvertTo-SmtpMigrationDomain -Domain $OldDomain }
    $filter = '(&(|(&(objectCategory=person)(objectClass=user))(objectClass=group)(objectClass=contact))(|(mail=*)(proxyAddresses=*)))'
    $objects = @(Get-MigAdReportObjects -Filter $filter -SearchBase $(if ($SearchBase) { $SearchBase.Trim() } else { $null }))
    if ($script:Fake -and $SearchBase) { $objects = @($objects | Where-Object { (Get-MigString $_ 'DistinguishedName') -like "*,$($SearchBase.Trim())" }) }
    $i = 0
    foreach ($o in $objects) {
        $i++
        if (($i % 50) -eq 0) { Invoke-MigProgress -Callback $OnProgress -Index $i -Total $objects.Count -Text 'Reading accounts' }
        if (-not (Get-MigString $o 'mail') -and @(Get-MigProxyList -AdObject $o).Count -eq 0) { continue }
        ConvertTo-MigAdReportRow -Object $o -OldDomain $OldDomain
    }
}

function Get-SmtpMigrationAdGroupMemberReport {
    <#
    .SYNOPSIS
        Direct members of every mail-enabled AD group. Read-only.
    #>
    param([scriptblock]$OnProgress)
    Assert-MigConnected -Directory AD
    if ($script:Fake) { return }
    $groups = @(Invoke-MigLdapSearch -Filter '(&(objectClass=group)(|(mail=*)(proxyAddresses=*)))')
    $i = 0
    foreach ($g in $groups) {
        $i++
        Invoke-MigProgress -Callback $OnProgress -Index $i -Total $groups.Count -Text "Reading members of $($g.Name)"
        $groupAddress = (@(Get-MigPrimarySmtp -ProxyAddresses @(Get-MigProxyList -AdObject $g)) -join '; ') -replace 'SMTP:', ''
        $members = @(Invoke-MigLdapSearch -Filter "(memberOf=$(Escape-MigLdapValue -Value $g.DistinguishedName))")
        if ($members.Count -eq 0) {
            [pscustomobject]@{ Group = $g.Name; GroupAddress = $groupAddress; Member = '(no members)'; MemberLogon = ''; MemberType = ''; MemberAddress = '' }
        }
        foreach ($m in $members) {
            [pscustomobject]@{
                Group         = $g.Name
                GroupAddress  = $groupAddress
                Member        = Get-MigString $m 'Name'
                MemberLogon   = Get-MigString $m 'sAMAccountName'
                MemberType    = Get-MigString $m 'ObjectClass'
                MemberAddress = Get-MigString $m 'mail'
            }
        }
    }
}

function Get-MigNameLookupFilter {
    # Pure function: LDAP filter used to find user accounts from a typed name. Unit-tested.
    param([Parameter(Mandatory = $true)][string]$Text)
    $t = $Text.Trim()
    $v = Escape-MigLdapValue -Value $t
    if ($t.Contains('@')) {
        return "(&(objectCategory=person)(objectClass=user)(|(mail=$v)(userPrincipalName=$v)(proxyAddresses=smtp:$v)))"
    }
    $clauses = New-Object System.Collections.Generic.List[string]
    $clauses.Add("(sAMAccountName=$v)")
    $clauses.Add("(name=*$v*)")
    $clauses.Add("(displayName=*$v*)")
    $first = $null; $last = $null
    if ($t.Contains(',')) {
        $parts = $t.Split(',', 2)
        $last = $parts[0].Trim(); $first = $parts[1].Trim()
    }
    else {
        $parts = @($t -split '\s+' | Where-Object { $_ })
        if ($parts.Count -ge 2) { $first = $parts[0]; $last = $parts[$parts.Count - 1] }
    }
    if ($first -and $last) {
        $f = Escape-MigLdapValue -Value $first
        $l = Escape-MigLdapValue -Value $last
        $clauses.Add("(&(givenName=$f*)(sn=$l*))")
    }
    return "(&(objectCategory=person)(objectClass=user)(|$($clauses -join '')))"
}

function Find-SmtpMigrationAccountsByName {
    <#
    .SYNOPSIS
        Finds the logon names (sAMAccountName) for a list of people typed as full names,
        "Last, First", logon names or email addresses. Every match is shown, so ambiguous
        names are obvious. Read-only.
    #>
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$Names, [scriptblock]$OnProgress)
    Assert-MigConnected -Directory AD
    $list = @($Names | ForEach-Object { ([string]$_) -split "`r?`n" } | ForEach-Object { $_.Trim() } | Where-Object { $_ -and -not $_.StartsWith('#') } | Select-Object -Unique)
    $i = 0
    foreach ($name in $list) {
        $i++
        Invoke-MigProgress -Callback $OnProgress -Index $i -Total $list.Count -Text "Looking up $name"
        if ($script:Fake) {
            $matches2 = @(Get-MigFakeObjects -Directory AD | Where-Object {
                    $_.ObjectClass -eq 'user' -and (((Get-MigString $_ 'sAMAccountName') -ieq $name) -or ((Get-MigString $_ 'Name') -like "*$name*") -or
                        ((Get-MigString $_ 'mail') -ieq $name) -or (@(Get-MigProxyList -AdObject $_) -icontains "smtp:$name"))
                } | ForEach-Object { $c = Copy-MigFakeObject -InputObject $_; $c | Add-Member -NotePropertyName Extra -NotePropertyValue @{} -Force; $c })
        }
        else {
            $matches2 = @(Invoke-MigLdapSearch -Filter (Get-MigNameLookupFilter -Text $name) -ExtraProperties $script:AdReportProperties -SizeLimit 50)
        }
        if ($matches2.Count -eq 0) {
            [pscustomobject]@{ Input = $name; Matches = 0; Name = '(not found)'; DisplayName = ''; SamAccountName = ''; Mail = ''; UserPrincipalName = ''; Enabled = ''; OU = '' }
            continue
        }
        foreach ($m in $matches2) {
            $row = ConvertTo-MigAdReportRow -Object $m
            [pscustomobject]@{ Input = $name; Matches = $matches2.Count; Name = $row.Name; DisplayName = $row.DisplayName; SamAccountName = $row.SamAccountName; Mail = $row.Mail; UserPrincipalName = $row.UserPrincipalName; Enabled = $row.Enabled; OU = $row.OU }
        }
    }
}

# =============================================================================
# Exchange reports (Exchange Online or Exchange Server)
# =============================================================================

function Get-SmtpMigrationMailboxReport {
    <#
    .SYNOPSIS
        Every mailbox with type, addresses, forwarding, holds and (optionally) size and last logon. Read-only.
    #>
    param([Parameter(Mandatory = $true)][ValidateSet('EXO', 'OnPrem')][string]$Source, [switch]$IncludeStatistics, [scriptblock]$OnProgress)
    $mailboxes = @(Invoke-MigExCmd -Source $Source -Name 'Get-Mailbox' -Parameters @{ ResultSize = 'Unlimited' })
    $i = 0
    foreach ($mb in $mailboxes) {
        $i++
        Invoke-MigProgress -Callback $OnProgress -Index $i -Total $mailboxes.Count -Text "Reading $(Get-MigString $mb 'DisplayName')"
        $size = ''; $items = ''; $lastLogon = ''
        if ($IncludeStatistics) {
            try {
                $id = $(if (Get-MigString $mb 'Guid') { Get-MigString $mb 'Guid' } else { Get-MigString $mb 'PrimarySmtpAddress' })
                $st = @(Invoke-MigExCmd -Source $Source -Name 'Get-MailboxStatistics' -Parameters @{ Identity = $id })[0]
                $size = ConvertTo-MigSizeMB (Get-MigProp $st 'TotalItemSize')
                $items = Get-MigFieldText $st 'ItemCount'
                $ll = Get-MigProp $st 'LastLogonTime'
                if ($ll) { $lastLogon = ([DateTime]$ll).ToString('yyyy-MM-dd') }
            }
            catch { $size = 'unavailable' }
        }
        [pscustomobject]@{
            DisplayName                = Get-MigFieldText $mb 'DisplayName'
            Alias                      = Get-MigFieldText $mb 'Alias'
            PrimarySmtpAddress         = Get-MigFieldText $mb 'PrimarySmtpAddress'
            UserPrincipalName          = Get-MigFieldText $mb 'UserPrincipalName'
            Type                       = Get-MigFieldText $mb 'RecipientTypeDetails'
            Aliases                    = @(Get-MigSmtpList -EmailAddresses (Get-MigProp $mb 'EmailAddresses') -SecondaryOnly) -join '; '
            SyncedFromAD               = $(if ($Source -eq 'EXO') { $(if ([bool](Get-MigProp $mb 'IsDirSynced')) { 'Yes' } else { 'No' }) } else { '' })
            Database                   = Get-MigFieldText $mb 'Database'
            ForwardingSmtpAddress      = Get-MigFieldText $mb 'ForwardingSmtpAddress'
            ForwardingAddress          = Get-MigFieldText $mb 'ForwardingAddress'
            KeepCopyWhenForwarding     = Get-MigFieldText $mb 'DeliverToMailboxAndForward'
            LitigationHold             = Get-MigFieldText $mb 'LitigationHoldEnabled'
            Archive                    = Get-MigFieldText $mb 'ArchiveStatus'
            HiddenFromAddressLists     = Get-MigFieldText $mb 'HiddenFromAddressListsEnabled'
            SizeMB                     = $size
            ItemCount                  = $items
            LastLogon                  = $lastLogon
            WhenCreated                = $(if (Get-MigProp $mb 'WhenCreated') { ([DateTime](Get-MigProp $mb 'WhenCreated')).ToString('yyyy-MM-dd') } else { '' })
            Guid                       = Get-MigFieldText $mb 'Guid'
        }
    }
}

function Get-SmtpMigrationGroupReport {
    <#
    .SYNOPSIS
        Distribution, mail-enabled security, dynamic and Microsoft 365 groups, plus their members.
        Emits objects with Kind 'Group' or 'Member'. Read-only.
    #>
    param([Parameter(Mandatory = $true)][ValidateSet('EXO', 'OnPrem')][string]$Source, [switch]$SkipMembers, [scriptblock]$OnProgress)

    $groups = New-Object System.Collections.Generic.List[object]
    foreach ($g in @(Invoke-MigExCmd -Source $Source -Name 'Get-DistributionGroup' -Parameters @{ ResultSize = 'Unlimited' })) { $groups.Add(@{ Kind = 'Distribution'; Object = $g }) }
    if (Test-MigExCommand -Source $Source -Name 'Get-DynamicDistributionGroup') {
        try { foreach ($g in @(Invoke-MigExCmd -Source $Source -Name 'Get-DynamicDistributionGroup' -Parameters @{ ResultSize = 'Unlimited' })) { $groups.Add(@{ Kind = 'Dynamic'; Object = $g }) } } catch { }
    }
    if ($Source -eq 'EXO') {
        try { foreach ($g in @(Invoke-MigExCmd -Source $Source -Name 'Get-UnifiedGroup' -Parameters @{ ResultSize = 'Unlimited' })) { $groups.Add(@{ Kind = 'Microsoft365'; Object = $g }) } } catch { }
    }

    $i = 0
    foreach ($entry in $groups) {
        $i++
        $g = $entry.Object
        $name = Get-MigFieldText $g 'DisplayName'
        if (-not $name) { $name = Get-MigFieldText $g 'Name' }
        Invoke-MigProgress -Callback $OnProgress -Index $i -Total $groups.Count -Text "Reading $name"
        $address = Get-MigFieldText $g 'PrimarySmtpAddress'
        $id = $(if (Get-MigString $g 'Guid') { Get-MigString $g 'Guid' } else { $address })

        $members = @()
        $memberNote = ''
        if (-not $SkipMembers) {
            try {
                if ($entry.Kind -eq 'Distribution') { $members = @(Invoke-MigExCmd -Source $Source -Name 'Get-DistributionGroupMember' -Parameters @{ Identity = $id; ResultSize = 'Unlimited' }) }
                elseif ($entry.Kind -eq 'Microsoft365') { $members = @(Invoke-MigExCmd -Source $Source -Name 'Get-UnifiedGroupLinks' -Parameters @{ Identity = $id; LinkType = 'Members'; ResultSize = 'Unlimited' }) }
                else { $memberNote = 'Dynamic: members are worked out from a filter' }
            }
            catch { $memberNote = "Could not read members: $($_.Exception.Message)" }
        }

        [pscustomobject]@{
            Kind                   = 'Group'
            Name                   = $name
            GroupType              = $(if ($entry.Kind -eq 'Distribution') { Get-MigFieldText $g 'RecipientTypeDetails' } else { $entry.Kind })
            PrimarySmtpAddress     = $address
            Aliases                = @(Get-MigSmtpList -EmailAddresses (Get-MigProp $g 'EmailAddresses') -SecondaryOnly) -join '; '
            Owners                 = Get-MigFieldText $g 'ManagedBy'
            MemberCount            = $(if ($memberNote) { '' } else { $members.Count })
            SyncedFromAD           = $(if ($Source -eq 'EXO') { $(if ([bool](Get-MigProp $g 'IsDirSynced')) { 'Yes' } else { 'No' }) } else { '' })
            OutsideSendersBlocked  = Get-MigFieldText $g 'RequireSenderAuthenticationEnabled'
            HiddenFromAddressLists = Get-MigFieldText $g 'HiddenFromAddressListsEnabled'
            Note                   = $memberNote
        }
        foreach ($m in $members) {
            [pscustomobject]@{
                Kind          = 'Member'
                Group         = $name
                GroupAddress  = $address
                Member        = $(if (Get-MigFieldText $m 'DisplayName') { Get-MigFieldText $m 'DisplayName' } else { Get-MigFieldText $m 'Name' })
                MemberAddress = Get-MigFieldText $m 'PrimarySmtpAddress'
                MemberType    = Get-MigFieldText $m 'RecipientTypeDetails'
            }
        }
    }
}

function Get-SmtpMigrationDelegationReport {
    <#
    .SYNOPSIS
        Full Access, Send As and Send on Behalf permissions on every mailbox. Read-only.
    #>
    param([Parameter(Mandatory = $true)][ValidateSet('EXO', 'OnPrem')][string]$Source, [scriptblock]$OnProgress)
    $mailboxes = @(Invoke-MigExCmd -Source $Source -Name 'Get-Mailbox' -Parameters @{ ResultSize = 'Unlimited' })
    $i = 0
    foreach ($mb in $mailboxes) {
        $i++
        $display = Get-MigFieldText $mb 'DisplayName'
        $address = Get-MigFieldText $mb 'PrimarySmtpAddress'
        $type = Get-MigFieldText $mb 'RecipientTypeDetails'
        $id = $(if (Get-MigString $mb 'Guid') { Get-MigString $mb 'Guid' } else { $address })
        Invoke-MigProgress -Callback $OnProgress -Index $i -Total $mailboxes.Count -Text "Reading permissions of $display"
        $row = { param($perm, $who) [pscustomobject]@{ Mailbox = $display; MailboxAddress = $address; MailboxType = $type; Permission = $perm; Delegate = $who } }

        try {
            foreach ($p in @(Invoke-MigExCmd -Source $Source -Name 'Get-MailboxPermission' -Parameters @{ Identity = $id })) {
                $user = Get-MigFieldText $p 'User'
                if ([bool](Get-MigProp $p 'IsInherited') -or (Get-MigProp $p 'Deny') -eq $true) { continue }
                if ($user -like 'NT AUTHORITY\*' -or $user -like 'S-1-5-*') { continue }
                if ((Get-MigFieldText $p 'AccessRights') -match 'FullAccess') { & $row 'FullAccess' $user }
            }
        }
        catch { & $row 'FullAccess' "(could not read: $($_.Exception.Message))" }

        try {
            if ($Source -eq 'EXO') {
                foreach ($p in @(Invoke-MigExCmd -Source $Source -Name 'Get-RecipientPermission' -Parameters @{ Identity = $id })) {
                    $trustee = Get-MigFieldText $p 'Trustee'
                    if ($trustee -like 'NT AUTHORITY\*' -or $trustee -like 'S-1-5-*') { continue }
                    if ((Get-MigFieldText $p 'AccessRights') -match 'SendAs') { & $row 'SendAs' $trustee }
                }
            }
            else {
                $dn = $(if (Get-MigString $mb 'DistinguishedName') { Get-MigString $mb 'DistinguishedName' } else { $id })
                foreach ($p in @(Invoke-MigExCmd -Source $Source -Name 'Get-ADPermission' -Parameters @{ Identity = $dn })) {
                    $user = Get-MigFieldText $p 'User'
                    if ([bool](Get-MigProp $p 'IsInherited') -or (Get-MigProp $p 'Deny') -eq $true) { continue }
                    if ($user -like 'NT AUTHORITY\*' -or $user -like 'S-1-5-*') { continue }
                    if ((Get-MigFieldText $p 'ExtendedRights') -match 'Send-As') { & $row 'SendAs' $user }
                }
            }
        }
        catch { & $row 'SendAs' "(could not read: $($_.Exception.Message))" }

        foreach ($d in @(Get-MigProp $mb 'GrantSendOnBehalfTo')) {
            if ($null -ne $d -and [string]$d) { & $row 'SendOnBehalf' ([string]$d) }
        }
    }
}

function Get-MigSafeRows {
    # Runs one inventory step; failures become a readable error row instead of stopping the report.
    param([string]$Label, [scriptblock]$Body, $Errors)
    try { & $Body }
    catch { $Errors.Add([pscustomobject]@{ Check = $Label; Status = 'ERROR'; Detail = $_.Exception.Message }) }
}

function Select-MigFields {
    param($InputObject, [string[]]$Names)
    $h = [ordered]@{}
    foreach ($n in $Names) { $h[$n] = Get-MigFieldText $InputObject $n }
    return [pscustomobject]$h
}

function Get-SmtpMigrationEnvironmentReport {
    <#
    .SYNOPSIS
        Configuration inventory plus readiness checks for a domain change. Read-only.
    .OUTPUTS
        @{ Tables = ordered name -> rows ; Checks = readiness rows (Check, Status, Detail) }
    #>
    param(
        [Parameter(Mandatory = $true)][ValidateSet('EXO', 'OnPrem')][string]$Source,
        [string]$OldDomain,
        [string]$NewDomain,
        [scriptblock]$OnProgress
    )
    if ($OldDomain) { $OldDomain = ConvertTo-SmtpMigrationDomain -Domain $OldDomain }
    if ($NewDomain) { $NewDomain = ConvertTo-SmtpMigrationDomain -Domain $NewDomain }
    Assert-MigExchange -Source $Source

    $tables = [ordered]@{}
    $checks = New-Object System.Collections.Generic.List[object]
    $errors = New-Object System.Collections.Generic.List[object]
    $steps = $(if ($Source -eq 'EXO') { 6 } else { 9 })
    $next = { param($text) $script:__migStep++; Invoke-MigProgress -Callback $OnProgress -Index $script:__migStep -Total $steps -Text $text }
    $script:__migStep = 0

    & $next 'Accepted domains'
    $domains = @(Get-MigSafeRows 'Accepted domains' { Invoke-MigExCmd -Source $Source -Name 'Get-AcceptedDomain' } $errors)
    $tables['AcceptedDomains'] = @($domains | ForEach-Object { Select-MigFields $_ @('Name', 'DomainName', 'DomainType', 'Default') })
    $domainNames = @($domains | ForEach-Object { (Get-MigFieldText $_ 'DomainName').ToLowerInvariant() })
    if ($NewDomain) {
        if ($domainNames -contains $NewDomain) { $checks.Add([pscustomobject]@{ Check = 'New domain accepted'; Status = 'OK'; Detail = "$NewDomain is an accepted domain." }) }
        else { $checks.Add([pscustomobject]@{ Check = 'New domain accepted'; Status = 'WARN'; Detail = "$NewDomain is NOT an accepted domain here. Add (and in Microsoft 365, verify) it before changing addresses." }) }
    }
    if ($OldDomain) {
        if ($domainNames -contains $OldDomain) { $checks.Add([pscustomobject]@{ Check = 'Old domain still accepted'; Status = 'OK'; Detail = "$OldDomain stays accepted, so mail to old addresses keeps arriving. Do not remove it." }) }
        else { $checks.Add([pscustomobject]@{ Check = 'Old domain still accepted'; Status = 'WARN'; Detail = "$OldDomain is not an accepted domain here. Mail to old addresses will not be delivered." }) }
    }
    if ($Source -eq 'EXO') {
        $routing = @($domainNames | Where-Object { $_ -like '*.mail.onmicrosoft.com' })
        if ($routing.Count -gt 0) { $checks.Add([pscustomobject]@{ Check = 'Hybrid routing domain'; Status = 'INFO'; Detail = "Routing domain: $($routing -join ', '). Use it for the hybrid mail routing options." }) }
    }

    & $next 'Organization'
    $tables['Organization'] = @(Get-MigSafeRows 'Organization' { Invoke-MigExCmd -Source $Source -Name 'Get-OrganizationConfig' } $errors | ForEach-Object { Select-MigFields $_ @('Name', 'DisplayName', 'AdminDisplayVersion', 'IsDehydrated', 'OAuth2ClientProfileEnabled') })

    & $next 'Remote domains and rules'
    $tables['RemoteDomains'] = @(Get-MigSafeRows 'Remote domains' { Invoke-MigExCmd -Source $Source -Name 'Get-RemoteDomain' } $errors | ForEach-Object { Select-MigFields $_ @('Name', 'DomainName', 'AutoForwardEnabled', 'AutoReplyEnabled') })
    $rules = @(Get-MigSafeRows 'Transport rules' { Invoke-MigExCmd -Source $Source -Name 'Get-TransportRule' -Parameters @{ ResultSize = 'Unlimited' } } $errors)
    $tables['TransportRules'] = @($rules | ForEach-Object { Select-MigFields $_ @('Name', 'State', 'Priority', 'Mode', 'Description') })
    if ($OldDomain) {
        $ruleHits = @($rules | Where-Object { (Get-MigFieldText $_ 'Description') -match [regex]::Escape($OldDomain) })
        if ($ruleHits.Count -gt 0) { $checks.Add([pscustomobject]@{ Check = 'Mail flow rules mention the old domain'; Status = 'WARN'; Detail = ($ruleHits | ForEach-Object { Get-MigFieldText $_ 'Name' }) -join '; ' }) }
    }

    if ($Source -eq 'EXO') {
        & $next 'Connectors'
        $tables['InboundConnectors'] = @(Get-MigSafeRows 'Inbound connectors' { Invoke-MigExCmd -Source EXO -Name 'Get-InboundConnector' } $errors | ForEach-Object { Select-MigFields $_ @('Name', 'Enabled', 'ConnectorType', 'SenderDomains', 'SenderIPAddresses', 'TlsSenderCertificateName') })
        $tables['OutboundConnectors'] = @(Get-MigSafeRows 'Outbound connectors' { Invoke-MigExCmd -Source EXO -Name 'Get-OutboundConnector' } $errors | ForEach-Object { Select-MigFields $_ @('Name', 'Enabled', 'ConnectorType', 'RecipientDomains', 'SmartHosts', 'TlsDomain') })
        & $next 'Recipients'
        $recipients = @(Get-MigSafeRows 'Recipients' { Invoke-MigExCmd -Source EXO -Name 'Get-EXORecipient' -Parameters @{ ResultSize = 'Unlimited'; Properties = 'IsDirSynced' } } $errors)
        $tables['RecipientCounts'] = @($recipients | Group-Object { "$(Get-MigFieldText $_ 'RecipientTypeDetails')|$(if ([bool](Get-MigProp $_ 'IsDirSynced')) { 'Synced' } else { 'Cloud-only' })" } | Sort-Object Name | ForEach-Object {
                $k = $_.Name.Split('|'); [pscustomobject]@{ RecipientType = $k[0]; Source = $k[1]; Count = $_.Count }
            })
        if ($OldDomain) {
            $onOld = @($recipients | Where-Object { (Get-MigFieldText $_ 'PrimarySmtpAddress').EndsWith("@$OldDomain", [StringComparison]::OrdinalIgnoreCase) })
            $cloudOnly = @($onOld | Where-Object { -not [bool](Get-MigProp $_ 'IsDirSynced') }).Count
            $checks.Add([pscustomobject]@{ Check = 'Recipients still on the old domain'; Status = 'INFO'; Detail = "$($onOld.Count) recipient(s) have their main address on @$OldDomain ($cloudOnly cloud-only, $($onOld.Count - $cloudOnly) synced from AD)." })
        }
        & $next 'Migration endpoints'
        $tables['MigrationEndpoints'] = @(Get-MigSafeRows 'Migration endpoints' { Invoke-MigExCmd -Source EXO -Name 'Get-MigrationEndpoint' } $errors | ForEach-Object { Select-MigFields $_ @('Identity', 'EndpointType', 'RemoteServer', 'MaxConcurrentMigrations') })
    }
    else {
        & $next 'Servers and databases'
        $servers = @(Get-MigSafeRows 'Exchange servers' { Invoke-MigExCmd -Source OnPrem -Name 'Get-ExchangeServer' } $errors)
        $tables['ExchangeServers'] = @($servers | ForEach-Object { Select-MigFields $_ @('Name', 'Edition', 'AdminDisplayVersion', 'ServerRole', 'Site') })
        $tables['MailboxDatabases'] = @(Get-MigSafeRows 'Mailbox databases' { Invoke-MigExCmd -Source OnPrem -Name 'Get-MailboxDatabase' } $errors | ForEach-Object { Select-MigFields $_ @('Name', 'Server', 'Recovery', 'ProhibitSendQuota') })

        & $next 'Email address policies'
        $policies = @(Get-MigSafeRows 'Email address policies' { Invoke-MigExCmd -Source OnPrem -Name 'Get-EmailAddressPolicy' } $errors)
        $tables['EmailAddressPolicies'] = @($policies | ForEach-Object {
                $o = Select-MigFields $_ @('Name', 'Priority', 'EnabledPrimarySMTPAddressTemplate', 'EnabledEmailAddressTemplates', 'RecipientFilter', 'IncludedRecipients')
                $o | Add-Member -NotePropertyName UsesOldDomain -NotePropertyValue $(if ($OldDomain -and ((Get-MigFieldText $_ 'EnabledEmailAddressTemplates') + ' ' + (Get-MigFieldText $_ 'EnabledPrimarySMTPAddressTemplate')) -match ('@' + [regex]::Escape($OldDomain) + '\b')) { 'Yes' } else { '' }) -PassThru
            })
        if ($OldDomain) {
            $oldPolicies = @($tables['EmailAddressPolicies'] | Where-Object { $_.UsesOldDomain -eq 'Yes' })
            foreach ($p in $oldPolicies) {
                $primaryOld = $p.EnabledPrimarySMTPAddressTemplate -match ('@' + [regex]::Escape($OldDomain) + '\b')
                $checks.Add([pscustomobject]@{
                        Check  = "Address policy '$($p.Name)'"
                        Status = $(if ($primaryOld) { 'WARN' } else { 'INFO' })
                        Detail = $(if ($primaryOld) { "Its main address template still uses @$OldDomain. Change it to @$NewDomain$(if (-not $NewDomain) { ' (the new domain)' }) before or right after the migration, or Exchange may switch addresses back." } else { "Adds @$OldDomain aliases. Keep it if old addresses must keep working." })
                    })
            }
        }

        & $next 'Connectors'
        $tables['SendConnectors'] = @(Get-MigSafeRows 'Send connectors' { Invoke-MigExCmd -Source OnPrem -Name 'Get-SendConnector' } $errors | ForEach-Object { Select-MigFields $_ @('Name', 'Enabled', 'AddressSpaces', 'SmartHosts', 'SourceTransportServers', 'Fqdn') })
        $tables['ReceiveConnectors'] = @(Get-MigSafeRows 'Receive connectors' { Invoke-MigExCmd -Source OnPrem -Name 'Get-ReceiveConnector' } $errors | ForEach-Object { Select-MigFields $_ @('Identity', 'Enabled', 'Bindings', 'RemoteIPRanges', 'PermissionGroups', 'Fqdn') })

        & $next 'Certificates'
        $certRows = New-Object System.Collections.Generic.List[object]
        foreach ($srv in $servers) {
            $sn = Get-MigFieldText $srv 'Name'
            foreach ($c in @(Get-MigSafeRows "Certificates on $sn" { Invoke-MigExCmd -Source OnPrem -Name 'Get-ExchangeCertificate' -Parameters @{ Server = $sn } } $errors)) {
                $row = Select-MigFields $c @('Thumbprint', 'Subject', 'CertificateDomains', 'Services', 'NotAfter', 'IsSelfSigned')
                $row | Add-Member -NotePropertyName Server -NotePropertyValue $sn
                $certRows.Add($row)
                $notAfter = Get-MigProp $c 'NotAfter'
                if ($notAfter -and ([DateTime]$notAfter) -lt (Get-Date).AddDays(30) -and (Get-MigFieldText $c 'Services') -ne 'None') {
                    $checks.Add([pscustomobject]@{ Check = "Certificate on $sn"; Status = 'WARN'; Detail = "$($row.Subject) expires $(([DateTime]$notAfter).ToString('yyyy-MM-dd'))." })
                }
            }
        }
        $tables['Certificates'] = $certRows.ToArray()
        if ($NewDomain -and $certRows.Count -gt 0) {
            $covers = @($certRows | Where-Object { $_.CertificateDomains -match ('(^|;\s*)(\*\.)?' + [regex]::Escape($NewDomain) + '($|;)') -or $_.CertificateDomains -match ('\.' + [regex]::Escape($NewDomain) + '($|;)') })
            $checks.Add([pscustomobject]@{ Check = 'Certificate covers the new domain'; Status = $(if ($covers.Count -gt 0) { 'OK' } else { 'INFO' }); Detail = $(if ($covers.Count -gt 0) { 'At least one certificate includes the new domain.' } else { "No certificate lists $NewDomain. Only needed if you will publish Outlook / OWA / Autodiscover names on the new domain." }) })
        }

        & $next 'Client access URLs'
        $vdirRows = New-Object System.Collections.Generic.List[object]
        foreach ($v in @(@{ Cmd = 'Get-OwaVirtualDirectory'; Type = 'OWA' }, @{ Cmd = 'Get-EcpVirtualDirectory'; Type = 'ECP' }, @{ Cmd = 'Get-WebServicesVirtualDirectory'; Type = 'EWS' },
                @{ Cmd = 'Get-ActiveSyncVirtualDirectory'; Type = 'ActiveSync' }, @{ Cmd = 'Get-OabVirtualDirectory'; Type = 'OAB' }, @{ Cmd = 'Get-MapiVirtualDirectory'; Type = 'MAPI' })) {
            if (-not (Test-MigExCommand -Source OnPrem -Name $v.Cmd)) { continue }
            $cmdName = $v.Cmd
            foreach ($d in @(Get-MigSafeRows $v.Type { Invoke-MigExCmd -Source OnPrem -Name $cmdName -Parameters @{ ADPropertiesOnly = $true } } $errors)) {
                $vdirRows.Add([pscustomobject]@{ Server = Get-MigFieldText $d 'Server'; Type = $v.Type; InternalUrl = Get-MigFieldText $d 'InternalUrl'; ExternalUrl = Get-MigFieldText $d 'ExternalUrl' })
            }
        }
        $casCmd = $(if (Test-MigExCommand -Source OnPrem -Name 'Get-ClientAccessService') { 'Get-ClientAccessService' } else { 'Get-ClientAccessServer' })
        foreach ($cas in @(Get-MigSafeRows 'Autodiscover' { Invoke-MigExCmd -Source OnPrem -Name $casCmd } $errors)) {
            $vdirRows.Add([pscustomobject]@{ Server = Get-MigFieldText $cas 'Name'; Type = 'Autodiscover (SCP)'; InternalUrl = Get-MigFieldText $cas 'AutoDiscoverServiceInternalUri'; ExternalUrl = '' })
        }
        $tables['ClientAccessUrls'] = $vdirRows.ToArray()
        if ($OldDomain) {
            $oldUrls = @($vdirRows | Where-Object { ($_.InternalUrl + ' ' + $_.ExternalUrl) -match ('[\./]' + [regex]::Escape($OldDomain) + '[/:]') })
            if ($oldUrls.Count -gt 0) { $checks.Add([pscustomobject]@{ Check = 'Client access names on the old domain'; Status = 'INFO'; Detail = "$($oldUrls.Count) URL(s) use @$OldDomain host names. They can stay; change them only if the old domain's DNS will go away." }) }
        }
    }

    foreach ($e in $errors) { $checks.Add($e) }
    if ($checks.Count -eq 0) { $checks.Add([pscustomobject]@{ Check = 'Inventory'; Status = 'OK'; Detail = 'Collected. Type the old and new domains on the Migrate tab for domain-change checks.' }) }
    return [pscustomobject]@{ Tables = $tables; Checks = $checks.ToArray() }
}

function Get-SmtpMigrationSyncStatusReport {
    <#
    .SYNOPSIS
        For each listed address (or every recipient): found in Microsoft 365, synced from AD or
        cloud-only, and whether it has a *.mail.onmicrosoft.com routing address. Read-only.
    #>
    param([string[]]$Identities, [scriptblock]$OnProgress)
    Assert-MigExchange -Source EXO
    $list = @($Identities | ForEach-Object { ([string]$_) -split "`r?`n" } | ForEach-Object { $_.Trim() } | Where-Object { $_ -and -not $_.StartsWith('#') } | Select-Object -Unique)

    $toRow = {
        param($inputText, $r)
        $addresses = @(Get-MigSmtpList -EmailAddresses (Get-MigProp $r 'EmailAddresses'))
        $routing = @($addresses | Where-Object { $_ -like '*.mail.onmicrosoft.com' })
        [pscustomobject]@{
            Input              = $inputText
            Found              = 'Yes'
            Name               = $(if (Get-MigFieldText $r 'DisplayName') { Get-MigFieldText $r 'DisplayName' } else { Get-MigFieldText $r 'Name' })
            PrimarySmtpAddress = Get-MigFieldText $r 'PrimarySmtpAddress'
            Type               = Get-MigFieldText $r 'RecipientTypeDetails'
            SyncedFromAD       = $(if ([bool](Get-MigProp $r 'IsDirSynced')) { 'Yes' } else { 'No (cloud-only)' })
            RoutingAddress     = $routing -join '; '
        }
    }

    if ($list.Count -eq 0) {
        foreach ($r in @(Invoke-MigExCmd -Source EXO -Name 'Get-EXORecipient' -Parameters @{ ResultSize = 'Unlimited'; Properties = 'IsDirSynced' })) { & $toRow '' $r }
        return
    }
    $i = 0
    foreach ($id in $list) {
        $i++
        Invoke-MigProgress -Callback $OnProgress -Index $i -Total $list.Count -Text "Checking $id"
        try {
            $r = @(Invoke-MigExCmd -Source EXO -Name 'Get-EXORecipient' -Parameters @{ Identity = $id; Properties = 'IsDirSynced' })
            if ($r.Count -eq 0) { throw 'not found' }
            & $toRow $id $r[0]
        }
        catch {
            [pscustomobject]@{ Input = $id; Found = 'No'; Name = ''; PrimarySmtpAddress = ''; Type = ''; SyncedFromAD = ''; RoutingAddress = '' }
        }
    }
}

function Get-SmtpMigrationMailboxMoveReport {
    <#
    .SYNOPSIS
        Exchange Online migration batches and each mailbox's move status. Read-only.
        Emits objects with Kind 'Batch' or 'Mailbox'.
    #>
    param([scriptblock]$OnProgress)
    Assert-MigExchange -Source EXO
    foreach ($b in @(Invoke-MigExCmd -Source EXO -Name 'Get-MigrationBatch')) {
        $row = Select-MigFields $b @('Identity', 'Status', 'MigrationType', 'TotalCount', 'SyncedCount', 'FinalizedCount', 'FailedCount', 'CreationDateTime', 'StartDateTime')
        $row | Add-Member -NotePropertyName Kind -NotePropertyValue 'Batch' -PassThru
    }
    $users = @(Invoke-MigExCmd -Source EXO -Name 'Get-MigrationUser' -Parameters @{ ResultSize = 'Unlimited' })
    $i = 0
    foreach ($u in $users) {
        $i++
        $id = Get-MigFieldText $u 'Identity'
        Invoke-MigProgress -Callback $OnProgress -Index $i -Total $users.Count -Text "Reading move of $id"
        $stats = $null
        try { $stats = @(Invoke-MigExCmd -Source EXO -Name 'Get-MigrationUserStatistics' -Parameters @{ Identity = $id })[0] } catch { }
        $source = $(if ($stats) { $stats } else { $u })
        [pscustomobject]@{
            Kind                 = 'Mailbox'
            Identity             = $id
            BatchId              = Get-MigFieldText $u 'BatchId'
            Status               = Get-MigFieldText $u 'Status'
            StatusDetail         = Get-MigFieldText $source 'StatusDetail'
            DataConsistencyScore = Get-MigFieldText $source 'DataConsistencyScore'
            PercentComplete      = Get-MigFieldText $source 'PercentageComplete'
            SkippedItems         = Get-MigFieldText $source 'SkippedItemCount'
            SyncedItems          = Get-MigFieldText $source 'SyncedItemCount'
            Error                = Get-MigFieldText $source 'Error'
        }
    }
}

# =============================================================================
# One entry point for the GUI / command line: runs a report and saves CSV files
# =============================================================================

function Export-SmtpMigrationReport {
    <#
    .SYNOPSIS
        Runs one report and saves it as CSV files in a new folder. Never changes anything.
    .OUTPUTS
        Folder, Files, Rows (the main table, for display), Summary (one line).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][ValidateSet('AdMailAccounts', 'AdGroupMembers', 'NameLookup', 'Mailboxes', 'Groups', 'Delegations', 'Environment', 'SyncStatus', 'MailboxMoves')][string]$Report,
        [ValidateSet('AD', 'EXO', 'OnPrem')][string]$Source = 'AD',
        [string]$OutputRoot,
        [string]$OldDomain,
        [string]$NewDomain,
        [string]$SearchBase,
        [string[]]$Identities,
        [switch]$IncludeStatistics,
        [scriptblock]$OnProgress
    )

    $adReports = @('AdMailAccounts', 'AdGroupMembers', 'NameLookup')
    if ($adReports -contains $Report) { $Source = 'AD' }
    elseif (@('SyncStatus', 'MailboxMoves') -contains $Report) {
        # Exchange Online only: use it unless another source was asked for explicitly.
        if ($PSBoundParameters.ContainsKey('Source') -and $Source -ne 'EXO') { throw 'This report is for Exchange Online.' }
        $Source = 'EXO'
    }
    elseif ($Source -eq 'AD') { throw 'Choose Exchange Online or Exchange server for this report.' }

    $files = [ordered]@{}
    $main = @()
    $summary = ''
    switch ($Report) {
        'AdMailAccounts' {
            $main = @(Get-SmtpMigrationAdMailReport -OldDomain $OldDomain -SearchBase $SearchBase -OnProgress $OnProgress)
            $files['AD-Mail-Accounts.csv'] = $main
            $summary = "$($main.Count) mail-enabled account(s)."
            if ($OldDomain) { $summary += " $(@($main | Where-Object { $_.OldDomainUsedFor -like '*Main address*' }).Count) still have their main address on @$OldDomain." }
        }
        'AdGroupMembers' {
            $main = @(Get-SmtpMigrationAdGroupMemberReport -OnProgress $OnProgress)
            $files['AD-Group-Members.csv'] = $main
            $summary = "$(@($main | Select-Object -ExpandProperty Group -Unique).Count) mail-enabled group(s), $($main.Count) membership row(s)."
        }
        'NameLookup' {
            if (@($Identities | Where-Object { $_ }).Count -eq 0) { throw 'Give the names to look up (one per line).' }
            $main = @(Find-SmtpMigrationAccountsByName -Names $Identities -OnProgress $OnProgress)
            $files['Name-Lookup.csv'] = $main
            $unique = @($main | Where-Object { $_.Matches -eq 1 })
            $files['Usernames-For-Input.csv'] = @($unique | ForEach-Object { [pscustomobject]@{ Username = $_.SamAccountName; LookedUpAs = $_.Input } })
            $inputs = @($main | Select-Object -ExpandProperty Input -Unique).Count
            $summary = "$inputs name(s): $($unique.Count) found exactly once, $(@($main | Where-Object { $_.Matches -gt 1 } | Select-Object -ExpandProperty Input -Unique).Count) ambiguous, $(@($main | Where-Object { $_.Matches -eq 0 }).Count) not found. Usernames-For-Input.csv can be used as the account list."
        }
        'Mailboxes' {
            $main = @(Get-SmtpMigrationMailboxReport -Source $Source -IncludeStatistics:$IncludeStatistics -OnProgress $OnProgress)
            $files['Mailboxes.csv'] = $main
            $summary = "$($main.Count) mailbox(es)."
        }
        'Groups' {
            $all = @(Get-SmtpMigrationGroupReport -Source $Source -OnProgress $OnProgress)
            $main = @($all | Where-Object { $_.Kind -eq 'Group' })
            $files['Groups.csv'] = $main
            $files['Group-Members.csv'] = @($all | Where-Object { $_.Kind -eq 'Member' })
            $summary = "$($main.Count) group(s)."
        }
        'Delegations' {
            $main = @(Get-SmtpMigrationDelegationReport -Source $Source -OnProgress $OnProgress)
            $files['Mailbox-Delegations.csv'] = $main
            $summary = "$($main.Count) delegated permission(s). Keep delegates who work together in the same migration batch."
        }
        'Environment' {
            $envReport = Get-SmtpMigrationEnvironmentReport -Source $Source -OldDomain $OldDomain -NewDomain $NewDomain -OnProgress $OnProgress
            $main = @($envReport.Checks)
            $files['Readiness-Checks.csv'] = $main
            foreach ($k in $envReport.Tables.Keys) { $files["$k.csv"] = @($envReport.Tables[$k]) }
            $summary = "$(@($main | Where-Object { $_.Status -eq 'WARN' }).Count) warning(s), $(@($main | Where-Object { $_.Status -eq 'ERROR' }).Count) part(s) could not be read."
        }
        'SyncStatus' {
            $main = @(Get-SmtpMigrationSyncStatusReport -Identities $Identities -OnProgress $OnProgress)
            $files['Sync-Status.csv'] = $main
            $summary = "$($main.Count) recipient(s): $(@($main | Where-Object { $_.SyncedFromAD -eq 'Yes' }).Count) synced, $(@($main | Where-Object { $_.SyncedFromAD -like 'No*' }).Count) cloud-only, $(@($main | Where-Object { $_.Found -eq 'No' }).Count) not found."
        }
        'MailboxMoves' {
            $all = @(Get-SmtpMigrationMailboxMoveReport -OnProgress $OnProgress)
            $main = @($all | Where-Object { $_.Kind -eq 'Mailbox' })
            $files['Migration-Batches.csv'] = @($all | Where-Object { $_.Kind -eq 'Batch' })
            $files['Mailbox-Moves.csv'] = $main
            $summary = "$(@($all | Where-Object { $_.Kind -eq 'Batch' }).Count) batch(es), $($main.Count) mailbox move(s), $(@($main | Where-Object { $_.Status -eq 'NeedsApproval' }).Count) need approval."
        }
    }

    $folder = New-SmtpMigrationOutputFolder -Root $OutputRoot -Label "Report-$Report"
    $written = New-Object System.Collections.Generic.List[string]
    foreach ($name in $files.Keys) {
        $path = Join-Path $folder $name
        Write-MigCsv -Rows @($files[$name]) -Path $path
        $written.Add($path)
    }
    Set-Content -LiteralPath (Join-Path $folder 'Summary.txt') -Value ("{0} report ({1}), {2}`r`n{3}" -f $Report, $Source, (Get-Date -Format 'yyyy-MM-dd HH:mm'), $summary) -Encoding UTF8

    return [pscustomobject]@{ Folder = $folder; Files = $written.ToArray(); Rows = $main; Summary = $summary }
}

# =============================================================================
# Mailbox type conversion (regular <-> shared)
# =============================================================================

function Get-MigMailboxTypeInfo {
    param([Parameter(Mandatory = $true)][ValidateSet('EXO', 'OnPrem')][string]$Source, [Parameter(Mandatory = $true)][string]$Identity)
    if ($Source -eq 'EXO') {
        $mb = @(Invoke-MigExCmd -Source EXO -Name 'Get-Mailbox' -Parameters @{ Identity = $Identity })
        if ($mb.Count -ne 1) { throw "Found $($mb.Count) mailboxes for '$Identity'." }
        $r = $mb[0]
        $command = 'Set-Mailbox'
    }
    else {
        $rec = @(Invoke-MigExCmd -Source OnPrem -Name 'Get-Recipient' -Parameters @{ Identity = $Identity })
        if ($rec.Count -ne 1) { throw "Found $($rec.Count) recipients for '$Identity'." }
        $r = $rec[0]
        $command = $(if ((Get-MigFieldText $r 'RecipientTypeDetails') -like 'Remote*') { 'Set-RemoteMailbox' } else { 'Set-Mailbox' })
    }
    return [pscustomobject]@{
        Name                 = $(if (Get-MigFieldText $r 'DisplayName') { Get-MigFieldText $r 'DisplayName' } else { Get-MigFieldText $r 'Name' })
        PrimarySmtpAddress   = Get-MigFieldText $r 'PrimarySmtpAddress'
        RecipientTypeDetails = Get-MigFieldText $r 'RecipientTypeDetails'
        IsDirSynced          = [bool](Get-MigProp $r 'IsDirSynced')
        LitigationHold       = [bool](Get-MigProp $r 'LitigationHoldEnabled')
        ArchiveStatus        = Get-MigFieldText $r 'ArchiveStatus'
        Identity             = $(if (Get-MigString $r 'Guid') { Get-MigString $r 'Guid' } else { Get-MigFieldText $r 'PrimarySmtpAddress' })
        Command              = $command
    }
}

function Get-MigMailboxTypeKind {
    # 'Shared', 'Regular' or '' for a RecipientTypeDetails value.
    param([string]$Type)
    if ($Type -eq 'SharedMailbox' -or $Type -eq 'RemoteSharedMailbox') { return 'Shared' }
    if ($Type -eq 'UserMailbox' -or $Type -eq 'RemoteUserMailbox') { return 'Regular' }
    return ''
}

function Get-SmtpMigrationMailboxTypePlan {
    <#
    .SYNOPSIS
        Preview of converting mailboxes to shared (or back to regular). Changes nothing.
    .PARAMETER Source
        EXO for cloud mailboxes that are not synced from AD. OnPrem for mailboxes on the
        Exchange server and for synced (remote) mailboxes, which must be converted on-premises.
    #>
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$Identities,
        [Parameter(Mandatory = $true)][ValidateSet('EXO', 'OnPrem')][string]$Source,
        [Parameter(Mandatory = $true)][ValidateSet('Shared', 'Regular')][string]$TargetType,
        [scriptblock]$OnProgress
    )
    Assert-MigExchange -Source $Source
    $list = @($Identities | ForEach-Object { ([string]$_) -split "`r?`n" } | ForEach-Object { $_.Trim() } | Where-Object { $_ -and -not $_.StartsWith('#') } | Select-Object -Unique)
    $seen = @{}
    $i = 0
    foreach ($id in $list) {
        $i++
        Invoke-MigProgress -Callback $OnProgress -Index $i -Total $list.Count -Text "Checking $id"
        $row = [ordered]@{ Status = ''; Input = $id; Name = ''; PrimarySmtpAddress = ''; Source = $Source; CurrentType = ''; NewType = $TargetType; Command = ''; Reason = ''; ObjectGUID = '' }
        try {
            $info = Get-MigMailboxTypeInfo -Source $Source -Identity $id
            $row.Name = $info.Name; $row.PrimarySmtpAddress = $info.PrimarySmtpAddress; $row.CurrentType = $info.RecipientTypeDetails
            $row.Command = $info.Command; $row.ObjectGUID = $info.Identity
            $kind = Get-MigMailboxTypeKind -Type $info.RecipientTypeDetails
            $notes = New-Object System.Collections.Generic.List[string]
            if ($seen.ContainsKey($info.Identity)) { $row.Status = 'SKIP'; $row.Reason = "Duplicate of '$($seen[$info.Identity])'." }
            elseif (-not $kind) { $row.Status = 'SKIP'; $row.Reason = "A $($info.RecipientTypeDetails) cannot be converted with this option." }
            elseif ($kind -eq $TargetType) { $row.Status = 'SKIP'; $row.Reason = "Already a $($TargetType.ToLowerInvariant()) mailbox." }
            elseif ($Source -eq 'EXO' -and $info.IsDirSynced) { $row.Status = 'SKIP'; $row.Reason = 'Synced from on-premises AD: convert it with "Exchange server" chosen instead, so both sides agree.' }
            else {
                $row.Status = 'READY'
                if ($Source -eq 'EXO' -and $TargetType -eq 'Shared') {
                    try {
                        $st = @(Invoke-MigExCmd -Source EXO -Name 'Get-MailboxStatistics' -Parameters @{ Identity = $info.Identity })[0]
                        $mb = ConvertTo-MigSizeMB (Get-MigProp $st 'TotalItemSize')
                        if ($mb -and $mb -gt 51200) { $notes.Add("Over 50 GB ($([Math]::Round($mb / 1024, 1)) GB): a shared mailbox this big still needs a license.") }
                    }
                    catch { }
                    if ($info.LitigationHold) { $notes.Add('On litigation hold: keep a license on it.') }
                    if ($info.ArchiveStatus -eq 'Active') { $notes.Add('Has an archive: an archive over 50 GB needs a license.') }
                    $notes.Add('After it converts you can remove the license.')
                }
                if ($TargetType -eq 'Regular') { $notes.Add('A regular mailbox needs a license; assign one within 30 days.') }
                if ($Source -eq 'OnPrem' -and $info.Command -eq 'Set-RemoteMailbox') { $notes.Add('Lives in Microsoft 365: the change reaches it after the next Entra Connect sync.') }
                $row.Reason = $notes -join ' '
            }
            if ($info.Identity) { $seen[$info.Identity] = $id }
        }
        catch {
            $row.Status = 'SKIP'
            $row.Reason = "Not found or not readable: $($_.Exception.Message)"
        }
        [pscustomobject]$row
    }
}

function Invoke-SmtpMigrationMailboxTypeChange {
    <#
    .SYNOPSIS
        Converts the READY mailboxes of a preview. Requires -Confirmation 'APPLY'.
        Saves PreChange-Backup.json first, so the "Undo a run" tab can convert them back.
    .OUTPUTS
        @{ Paths; Results }
    #>
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Plan,
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Confirmation,
        [string]$OutputRoot,
        [scriptblock]$OnProgress
    )
    if ($Confirmation -cne 'APPLY') { throw 'Confirmation must be exactly APPLY (uppercase). No changes were made.' }
    $ready = @($Plan | Where-Object { $_.Status -eq 'READY' })
    if ($ready.Count -eq 0) { throw 'Nothing is READY.' }
    $source = [string]$ready[0].Source
    Assert-MigExchange -Source $source

    $folder = New-SmtpMigrationOutputFolder -Root $OutputRoot -Label 'MailboxType'
    $paths = [pscustomobject]@{
        Folder     = $folder
        BackupJson = Join-Path $folder 'PreChange-Backup.json'
        PlanCsv    = Join-Path $folder 'Preflight-Plan.csv'
        ResultsCsv = Join-Path $folder 'PostChange-Results.csv'
    }
    $document = [pscustomobject]@{
        FormatVersion = 3
        Tool          = 'SmtpMigration'
        Kind          = 'MailboxType'
        Settings      = [pscustomobject]@{ Source = $source; TargetType = [string]$ready[0].NewType; CreatedUtc = (Get-Date).ToUniversalTime().ToString('o') }
        Objects       = @($ready | ForEach-Object { [pscustomobject]@{ Directory = $source; ObjectType = 'Mailbox'; Name = $_.Name; SamAccountName = $_.PrimarySmtpAddress; ObjectGUID = $_.ObjectGUID; MailboxType = $_.CurrentType } })
    }
    $document | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $paths.BackupJson -Encoding UTF8
    Write-MigCsv -Rows @($Plan) -Path $paths.PlanCsv

    $results = New-Object System.Collections.Generic.List[object]
    $i = 0
    foreach ($item in $ready) {
        $i++
        Invoke-MigProgress -Callback $OnProgress -Index $i -Total $ready.Count -Text "Converting $($item.Name)"
        $written = $false
        try {
            $now = Get-MigMailboxTypeInfo -Source $source -Identity $item.ObjectGUID
            if ($now.RecipientTypeDetails -ne $item.CurrentType) { throw "The mailbox changed after the preview (now $($now.RecipientTypeDetails)). Nothing was changed." }
            $written = $true
            Invoke-MigExCmd -Source $source -Name $now.Command -Parameters @{ Identity = $item.ObjectGUID; Type = [string]$item.NewType } | Out-Null
            $after = Get-MigMailboxTypeInfo -Source $source -Identity $item.ObjectGUID
            if ((Get-MigMailboxTypeKind -Type $after.RecipientTypeDetails) -ne $item.NewType) { throw "Verification failed: the mailbox is still $($after.RecipientTypeDetails). Check again in a few minutes." }
            $results.Add([pscustomobject]@{ Result = 'SUCCESS'; Name = $item.Name; PrimarySmtpAddress = $item.PrimarySmtpAddress; OldType = $item.CurrentType; NewType = $after.RecipientTypeDetails; PartialChange = 'No'; Error = ''; ObjectGUID = $item.ObjectGUID })
        }
        catch {
            $results.Add([pscustomobject]@{ Result = 'FAILED'; Name = $item.Name; PrimarySmtpAddress = $item.PrimarySmtpAddress; OldType = $item.CurrentType; NewType = ''; PartialChange = $(if ($written) { 'POSSIBLY - check it' } else { 'No' }); Error = $_.Exception.Message; ObjectGUID = $item.ObjectGUID })
        }
    }
    Write-MigCsv -Rows $results.ToArray() -Path $paths.ResultsCsv
    return [pscustomobject]@{ Paths = $paths; Results = $results.ToArray() }
}

function Get-MigMailboxTypeRollbackPlan {
    param([Parameter(Mandatory = $true)]$Document, [string[]]$ObjectGUID, [scriptblock]$OnProgress)
    $source = [string]$Document.Settings.Source
    Assert-MigExchange -Source $source
    $entries = @($Document.Objects | Where-Object { $null -ne $_ })
    if ($ObjectGUID) { $entries = @($entries | Where-Object { $ObjectGUID -contains $_.ObjectGUID }) }
    $i = 0
    foreach ($entry in $entries) {
        $i++
        Invoke-MigProgress -Callback $OnProgress -Index $i -Total $entries.Count -Text "Comparing $($entry.Name)"
        $row = [ordered]@{
            Directory = $source; ObjectType = 'Mailbox'; Name = $entry.Name; SamAccountName = $entry.SamAccountName; Status = ''
            CurrentPrimarySMTP = $entry.SamAccountName; RestorePrimarySMTP = $entry.SamAccountName; AddressesToRemove = ''; AddressesToRestore = ''
            CurrentType = ''; RestoreType = [string]$entry.MailboxType; Kind = 'MailboxType'; Note = ''; ObjectGUID = $entry.ObjectGUID
        }
        try {
            $now = Get-MigMailboxTypeInfo -Source $source -Identity $entry.ObjectGUID
            $row.CurrentType = $now.RecipientTypeDetails
            if ((Get-MigMailboxTypeKind -Type $now.RecipientTypeDetails) -eq (Get-MigMailboxTypeKind -Type $entry.MailboxType)) { $row.Status = 'UNCHANGED'; $row.Note = "Already $($now.RecipientTypeDetails)." }
            else { $row.Status = 'RESTORE'; $row.Note = "Mailbox type: $($now.RecipientTypeDetails) -> back to $($entry.MailboxType)." }
        }
        catch { $row.Status = 'NOT FOUND'; $row.Note = $_.Exception.Message }
        [pscustomobject]$row
    }
}

function Invoke-MigMailboxTypeRollbackItem {
    param([Parameter(Mandatory = $true)]$Item)
    $source = [string]$Item.Directory
    $target = Get-MigMailboxTypeKind -Type ([string]$Item.RestoreType)
    $now = Get-MigMailboxTypeInfo -Source $source -Identity $Item.ObjectGUID
    Invoke-MigExCmd -Source $source -Name $now.Command -Parameters @{ Identity = $Item.ObjectGUID; Type = $target } | Out-Null
    $after = Get-MigMailboxTypeInfo -Source $source -Identity $Item.ObjectGUID
    if ((Get-MigMailboxTypeKind -Type $after.RecipientTypeDetails) -ne $target) { throw "Verification failed: the mailbox is $($after.RecipientTypeDetails)." }
}

# =============================================================================
# Mailbox moves stuck in NeedsApproval (Exchange Online)
# =============================================================================

function Get-SmtpMigrationMovesNeedingApproval {
    <#
    .SYNOPSIS
        Mailbox moves waiting for an administrator to accept skipped (bad or missing) items. Read-only.
    #>
    param([string]$BatchId)
    Assert-MigExchange -Source EXO
    $params = @{ ResultSize = 'Unlimited' }
    if ($BatchId) { $params['BatchId'] = $BatchId }
    foreach ($u in @(Invoke-MigExCmd -Source EXO -Name 'Get-MigrationUser' -Parameters $params)) {
        if ((Get-MigFieldText $u 'Status') -ne 'NeedsApproval') { continue }
        $stats = $null
        try { $stats = @(Invoke-MigExCmd -Source EXO -Name 'Get-MigrationUserStatistics' -Parameters @{ Identity = (Get-MigFieldText $u 'Identity') })[0] } catch { }
        [pscustomobject]@{
            Status               = 'READY'
            Identity             = Get-MigFieldText $u 'Identity'
            BatchId              = Get-MigFieldText $u 'BatchId'
            MoveStatus           = 'NeedsApproval'
            DataConsistencyScore = $(if ($stats) { Get-MigFieldText $stats 'DataConsistencyScore' } else { Get-MigFieldText $u 'DataConsistencyScore' })
            SkippedItems         = $(if ($stats) { Get-MigFieldText $stats 'SkippedItemCount' } else { '' })
            Reason               = 'Approving accepts that the skipped items are not copied.'
        }
    }
}

function Approve-SmtpMigrationSkippedItems {
    <#
    .SYNOPSIS
        Approves the skipped items of the listed moves so they can complete. Requires -Confirmation 'APPROVE'.
        The skipped items are not copied; this cannot be undone.
    #>
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Moves,
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Confirmation
    )
    if ($Confirmation -cne 'APPROVE') { throw 'Confirmation must be exactly APPROVE (uppercase). Nothing was approved.' }
    Assert-MigExchange -Source EXO
    foreach ($m in @($Moves | Where-Object { $_.Status -eq 'READY' })) {
        try {
            Invoke-MigExCmd -Source EXO -Name 'Set-MigrationUser' -Parameters @{ Identity = $m.Identity; ApproveSkippedItems = $true } | Out-Null
            [pscustomobject]@{ Result = 'SUCCESS'; Identity = $m.Identity; BatchId = $m.BatchId; Error = '' }
        }
        catch {
            [pscustomobject]@{ Result = 'FAILED'; Identity = $m.Identity; BatchId = $m.BatchId; Error = $_.Exception.Message }
        }
    }
}
