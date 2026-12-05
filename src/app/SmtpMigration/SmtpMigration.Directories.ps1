# Directory adapters for the SmtpMigration module (dot-sourced by SmtpMigration.psm1).
#
# Three back-ends sit behind the same small set of functions:
#   AD   - on-premises Active Directory over LDAP using .NET System.DirectoryServices.
#          No RSAT / ActiveDirectory module needed: works on any domain-joined
#          Windows machine (Server 2012 / PowerShell 3.0 and later).
#   EXO  - Exchange Online, for cloud-only mailboxes and groups, through
#          Microsoft's ExchangeOnlineManagement module (needs PowerShell 5.1 + .NET 4.7.2).
#   Demo - an in-memory store holding both AD and EXO objects (tests and demo mode).
#
# Every normalized object has these properties:
#   Directory ('AD' or 'EXO'), ObjectClass (user/group/contact/other), ObjectGUID,
#   sAMAccountName, Name, DistinguishedName, mail, proxyAddresses (string[]),
#   UserPrincipalName, RecipientTypeDetails, IsDirSynced
# AD objects also carry the Exchange attributes used for hybrid mail routing
# (empty when the forest has no Exchange schema):
#   targetAddress, mailNickname, HomeMDB, MoveStatus, AddressPolicyEnabled
# For EXO objects mail = PrimarySmtpAddress, proxyAddresses = EmailAddresses,
# sAMAccountName = Alias and ObjectGUID = the Exchange object Guid.

Add-Type -AssemblyName System.DirectoryServices

$script:Ad = @{
    Connected          = $false
    Mode               = $null          # 'ActiveDirectory' or 'Demo'
    Server             = $null
    DomainDN           = $null
    DomainName         = $null
    ConfigDN           = $null
    UserName           = $null
    Password           = $null
    ConflictServer     = $null
    ConflictSearchBase = $null
    ExtraProperties    = @()            # Exchange attributes present in this forest's schema
}

$script:Cloud = @{
    Connected       = $false
    Mode            = $null             # 'ExchangeOnline' or 'Demo'
    Organization    = $null
    AcceptedDomains = @()
}

$script:Fake = $null

$script:CloudMailboxTypes = @('UserMailbox', 'SharedMailbox', 'RoomMailbox', 'EquipmentMailbox')
$script:CloudGroupTypes = @('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup', 'MailNonUniversalGroup')
$script:CloudSupportedTypes = @($script:CloudMailboxTypes + @('MailUser') + $script:CloudGroupTypes + @('GroupMailbox'))
$script:AdBaseProperties = @('objectGUID', 'objectClass', 'sAMAccountName', 'name', 'distinguishedName', 'mail', 'proxyAddresses', 'userPrincipalName')
# Exchange schema attributes. Read only when the forest has them (a forest that never
# had Exchange has no targetAddress), because asking for an unknown attribute fails.
$script:AdExchangeProperties = @('targetAddress', 'mailNickname', 'msExchRecipientTypeDetails', 'homeMDB', 'msExchPoliciesExcluded', 'msExchMailboxMoveStatus')
# Exchange's "do not apply email address policy" marker in msExchPoliciesExcluded.
$script:PolicyExcludedGuid = '{26491cfc-9e50-4857-861b-0cb8df22b5d7}'
$script:AdRecipientTypes = @{
    '1' = 'UserMailbox'; '2' = 'LinkedMailbox'; '4' = 'SharedMailbox'; '8' = 'LegacyMailbox'; '16' = 'RoomMailbox'; '32' = 'EquipmentMailbox'
    '64' = 'MailContact'; '128' = 'MailUser'; '256' = 'MailUniversalDistributionGroup'; '512' = 'MailNonUniversalGroup'
    '1024' = 'MailUniversalSecurityGroup'; '2048' = 'DynamicDistributionGroup'; '2147483648' = 'RemoteUserMailbox'
    '8589934592' = 'RemoteRoomMailbox'; '17179869184' = 'RemoteEquipmentMailbox'; '34359738368' = 'RemoteSharedMailbox'
}

function Get-MigAdPropertyList {
    return [string[]]@($script:AdBaseProperties + @($script:Ad.ExtraProperties))
}

function Get-MigExchangeSchemaProperties {
    # Returns the Exchange attributes that exist in the forest schema.
    param([string]$Server, [string]$SchemaDN)
    $found = New-Object System.Collections.Generic.List[string]
    $root = New-MigDirectoryEntry -Path "LDAP://$Server/$SchemaDN"
    $searcher = New-Object System.DirectoryServices.DirectorySearcher($root)
    $clauses = ($script:AdExchangeProperties | ForEach-Object { "(lDAPDisplayName=$_)" }) -join ''
    $searcher.Filter = "(&(objectClass=attributeSchema)(|$clauses))"
    $searcher.SearchScope = [System.DirectoryServices.SearchScope]::OneLevel
    [void]$searcher.PropertiesToLoad.Add('lDAPDisplayName')
    $results = $null
    try {
        $results = $searcher.FindAll()
        foreach ($r in $results) { foreach ($n in $r.Properties['ldapdisplayname']) { $found.Add([string]$n) } }
    }
    finally {
        if ($results) { $results.Dispose() }
        $searcher.Dispose()
        $root.Dispose()
    }
    # Keep the canonical spelling and order.
    foreach ($p in $script:AdExchangeProperties) { if ($found -icontains $p) { $p } }
}

# =============================================================================
# Connection management
# =============================================================================

function Connect-SmtpMigrationDirectory {
    <#
    .SYNOPSIS
        Connects to on-premises AD over LDAP. No RSAT needed.
    .PARAMETER Server
        Domain controller to use for every read and write. Default: a discovered writable DC.
    .PARAMETER DomainName
        DNS name of the domain. Default: the domain this computer belongs to.
    .PARAMETER Credential
        Alternate credentials (for example a delegated admin account). Default: the signed-in user.
    .PARAMETER ConflictServer
        Where duplicate-address checks run. Default: -Server. In a multi-domain forest,
        use a global catalog such as "gc01.corp.local:3268" with -ConflictSearchBase set to the forest root DN.
    #>
    [CmdletBinding()]
    param(
        [string]$Server,
        [string]$DomainName,
        [System.Management.Automation.PSCredential]$Credential,
        [string]$ConflictServer,
        [string]$ConflictSearchBase
    )

    $user = $null
    $pass = $null
    if ($Credential) {
        $user = $Credential.UserName
        $pass = $Credential.GetNetworkCredential().Password
    }

    if ([string]::IsNullOrWhiteSpace($Server)) {
        try {
            if ($DomainName -or $Credential) {
                if (-not $DomainName) { $DomainName = [System.DirectoryServices.ActiveDirectory.Domain]::GetComputerDomain().Name }
                if ($user) {
                    $context = New-Object System.DirectoryServices.ActiveDirectory.DirectoryContext('Domain', $DomainName, $user, $pass)
                }
                else {
                    $context = New-Object System.DirectoryServices.ActiveDirectory.DirectoryContext('Domain', $DomainName)
                }
                $domain = [System.DirectoryServices.ActiveDirectory.Domain]::GetDomain($context)
            }
            else {
                $domain = [System.DirectoryServices.ActiveDirectory.Domain]::GetComputerDomain()
            }
            $dc = $domain.FindDomainController([System.DirectoryServices.ActiveDirectory.LocatorOptions]::WriteableRequired)
            $Server = $dc.Name
        }
        catch {
            throw "Could not find a domain controller automatically ($($_.Exception.Message)). Make sure this computer is joined to the domain, or type a domain controller name."
        }
    }

    $Server = $Server.Trim()

    $script:Ad.UserName = $user
    $script:Ad.Password = $pass
    $script:Ad.Server = $Server

    try {
        $root = New-MigDirectoryEntry -Path "LDAP://$Server/RootDSE"
        $root.psbase.RefreshCache([string[]]@('defaultNamingContext', 'configurationNamingContext', 'schemaNamingContext', 'dnsHostName'))
        $domainDN = [string]$root.psbase.Properties['defaultNamingContext'].Value
        $configDN = [string]$root.psbase.Properties['configurationNamingContext'].Value
        $schemaDN = [string]$root.psbase.Properties['schemaNamingContext'].Value
        if (-not $domainDN) { throw 'The domain controller did not return its naming context.' }
    }
    catch {
        $script:Ad.Connected = $false
        throw "Could not connect to '$Server': $($_.Exception.Message)"
    }

    $extra = @()
    try { if ($schemaDN) { $extra = @(Get-MigExchangeSchemaProperties -Server $Server -SchemaDN $schemaDN) } } catch { $extra = @() }
    $script:Ad.ExtraProperties = $extra

    $script:Ad.Connected = $true
    $script:Ad.Mode = 'ActiveDirectory'
    $script:Ad.DomainDN = $domainDN
    $script:Ad.ConfigDN = $configDN
    $script:Ad.DomainName = ($domainDN -replace '^DC=', '' -replace ',DC=', '.')
    $script:Ad.ConflictServer = $(if ([string]::IsNullOrWhiteSpace($ConflictServer)) { $Server } else { $ConflictServer.Trim() })
    $script:Ad.ConflictSearchBase = $(if ([string]::IsNullOrWhiteSpace($ConflictSearchBase)) { $domainDN } else { $ConflictSearchBase.Trim() })
    if ($script:Fake) { $script:Fake = $null; $script:Cloud.Connected = $false }

    return [pscustomobject]@{
        Mode           = 'ActiveDirectory'
        Server         = $Server
        Domain         = $script:Ad.DomainName
        ConflictServer = $script:Ad.ConflictServer
        User           = $(if ($user) { $user } else { [Environment]::UserDomainName + '\' + [Environment]::UserName })
        ExchangeSchema = ($extra -contains 'targetAddress')
    }
}

function Get-SmtpMigrationCloudPrerequisites {
    <#
    .SYNOPSIS
        Checks what this computer needs for the Exchange Online part. Each row has Check, Ok, Detail.
    #>
    $rows = New-Object System.Collections.Generic.List[object]

    $psOk = $PSVersionTable.PSVersion -ge [version]'5.1'
    $rows.Add([pscustomobject]@{
            Check  = 'PowerShell 5.1 or later'
            Ok     = $psOk
            Detail = $(if ($psOk) { "Found $($PSVersionTable.PSVersion)." } else { "Found $($PSVersionTable.PSVersion). Install Windows Management Framework 5.1 (free from Microsoft; supports Server 2012 and 2012 R2), then restart." })
        })

    $release = 0
    try {
        $key = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' -ErrorAction Stop
        if ($key.PSObject.Properties['Release']) { $release = [int]$key.Release }
    }
    catch { }
    $netOk = ($PSVersionTable.PSEdition -eq 'Core') -or ($release -ge 461808)
    $rows.Add([pscustomobject]@{
            Check  = '.NET Framework 4.7.2 or later'
            Ok     = $netOk
            Detail = $(if ($netOk) { 'Found.' } else { 'Not found. Install .NET Framework 4.8 (free from Microsoft; supports Server 2012 and 2012 R2), then restart.' })
        })

    $module = @(Get-Module -ListAvailable -Name ExchangeOnlineManagement | Sort-Object Version -Descending)
    $modOk = $module.Count -gt 0 -and $module[0].Version -ge [version]'3.0.0'
    $rows.Add([pscustomobject]@{
            Check  = 'ExchangeOnlineManagement module 3.x'
            Ok     = $modOk
            Detail = $(if ($modOk) { "Found $($module[0].Version)." } elseif ($module.Count -gt 0) { "Found old version $($module[0].Version). Use 'Install Exchange Online module' to update." } else { "Not installed. Use 'Install Exchange Online module' (needs internet access)." })
        })

    foreach ($r in $rows) { $r }
}

function Install-SmtpMigrationExchangeModule {
    <#
    .SYNOPSIS
        Installs or updates Microsoft's ExchangeOnlineManagement module for the current user.
    #>
    if ($PSVersionTable.PSVersion -lt [version]'5.1') {
        throw 'PowerShell 5.1 is required first. Install Windows Management Framework 5.1, restart, and try again.'
    }
    try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }

    if (-not (Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue)) {
        Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force -ErrorAction Stop | Out-Null
    }
    Install-Module -Name ExchangeOnlineManagement -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
}

function Connect-SmtpMigrationExchangeOnline {
    <#
    .SYNOPSIS
        Signs in to Exchange Online (a Microsoft sign-in window opens).
    .PARAMETER Environment
        O365Default (commercial and GCC), O365USGovGCCHigh, O365USGovDoD, O365China.
    #>
    [CmdletBinding()]
    param(
        [string]$UserPrincipalName,
        [ValidateSet('O365Default', 'O365USGovGCCHigh', 'O365USGovDoD', 'O365China')][string]$Environment = 'O365Default'
    )

    $missing = @(Get-SmtpMigrationCloudPrerequisites | Where-Object { -not $_.Ok })
    if ($missing.Count -gt 0) {
        throw ("This computer is missing what Exchange Online needs:`n" + (($missing | ForEach-Object { "- $($_.Check): $($_.Detail)" }) -join "`n"))
    }

    Import-Module ExchangeOnlineManagement -ErrorAction Stop -Verbose:$false

    $splat = @{ ShowBanner = $false; ExchangeEnvironmentName = $Environment; ErrorAction = 'Stop' }
    if ($UserPrincipalName) { $splat['UserPrincipalName'] = $UserPrincipalName }
    # The Windows sign-in broker (WAM) in recent module versions can fail inside a
    # GUI launched without a console; the browser sign-in is more dependable here.
    $connectCmd = Get-Command Connect-ExchangeOnline -ErrorAction Stop
    if ($connectCmd.Parameters.ContainsKey('DisableWAM')) { $splat['DisableWAM'] = $true }
    Connect-ExchangeOnline @splat | Out-Null

    $org = Get-OrganizationConfig -ErrorAction Stop
    $domains = @(Get-AcceptedDomain -ErrorAction Stop | ForEach-Object { ([string]$_.DomainName).ToLowerInvariant() })

    $script:Cloud.Connected = $true
    $script:Cloud.Mode = 'ExchangeOnline'
    $script:Cloud.Organization = [string]$org.Name
    $script:Cloud.AcceptedDomains = $domains

    return [pscustomobject]@{ Mode = 'ExchangeOnline'; Organization = $script:Cloud.Organization; AcceptedDomains = $domains }
}

function Disconnect-SmtpMigrationExchangeOnline {
    if ($script:Cloud.Mode -eq 'ExchangeOnline') {
        try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop | Out-Null } catch { }
    }
    $script:Cloud.Connected = $false
    $script:Cloud.Mode = $null
}

function Get-SmtpMigrationConnection {
    return [pscustomobject]@{
        AdConnected    = $script:Ad.Connected
        AdMode         = $script:Ad.Mode
        AdServer       = $script:Ad.Server
        CloudConnected = $script:Cloud.Connected
        CloudMode      = $script:Cloud.Mode
        Organization   = $script:Cloud.Organization
    }
}

function Get-MigDirectoryMode {
    param([ValidateSet('AD', 'EXO')][string]$Directory)
    if ($Directory -eq 'EXO') { return $script:Cloud.Mode }
    return $script:Ad.Mode
}

function Get-MigDirectoryServer {
    param([ValidateSet('AD', 'EXO')][string]$Directory)
    if ($Directory -eq 'EXO') { return $script:Cloud.Organization }
    return $script:Ad.Server
}

function Assert-MigConnected {
    param([ValidateSet('AD', 'EXO')][string]$Directory = 'AD')
    if ($Directory -eq 'EXO' -and -not $script:Cloud.Connected) { throw 'Not connected to Exchange Online. Connect first.' }
    if ($Directory -eq 'AD' -and -not $script:Ad.Connected) { throw 'Not connected to Active Directory. Connect first.' }
}

# =============================================================================
# Demo / test store
# =============================================================================

function Connect-SmtpMigrationFakeDirectory {
    <#
    .SYNOPSIS
        Switches the engine to an in-memory store (tests and demo mode). Never touches AD or Exchange Online.
    .PARAMETER AcceptedDomains
        When given, the fake Exchange Online side is "connected" with these accepted domains.
    #>
    [CmdletBinding()]
    param(
        [AllowEmptyCollection()][object[]]$Objects = @(),
        [string[]]$UpnSuffixes = @(),
        [string[]]$AcceptedDomains
    )

    $list = New-Object System.Collections.Generic.List[object]
    foreach ($o in @($Objects)) { $list.Add((Copy-MigFakeObject -InputObject $o)) }

    $script:Fake = @{ Objects = $list; UpnSuffixes = @($UpnSuffixes); FailOn = @{}; Members = @{}; WriteCount = 0; Ous = @('OU=Staff,OU=Demo,DC=demo,DC=local', 'OU=Shared Mailboxes,OU=Demo,DC=demo,DC=local', 'OU=Groups,OU=Demo,DC=demo,DC=local') }

    $script:Ad.Connected = $true
    $script:Ad.Mode = 'Demo'
    $script:Ad.Server = 'demo-dc'
    $script:Ad.DomainName = 'demo.local'
    $script:Ad.ExtraProperties = @($script:AdExchangeProperties)

    $script:Cloud.Connected = $false
    $script:Cloud.Mode = $null
    $script:Cloud.Organization = $null
    $script:Cloud.AcceptedDomains = @()
    if ($PSBoundParameters.ContainsKey('AcceptedDomains')) { Connect-SmtpMigrationFakeCloud -AcceptedDomains $AcceptedDomains | Out-Null }

    return [pscustomobject]@{ Mode = 'Demo'; Server = 'demo-dc'; Domain = 'demo.local'; ConflictServer = 'demo-dc'; User = 'demo'; ExchangeSchema = $true }
}

function Connect-SmtpMigrationFakeCloud {
    param([string[]]$AcceptedDomains = @())
    Assert-MigFake
    $script:Cloud.Connected = $true
    $script:Cloud.Mode = 'Demo'
    $script:Cloud.Organization = 'demo-tenant'
    $script:Cloud.AcceptedDomains = @($AcceptedDomains | ForEach-Object { $_.ToLowerInvariant() })
    return [pscustomobject]@{ Mode = 'Demo'; Organization = 'demo-tenant'; AcceptedDomains = $script:Cloud.AcceptedDomains }
}

function New-SmtpMigrationFakeObject {
    [CmdletBinding()]
    param(
        [ValidateSet('User', 'Group', 'Contact')][string]$Type = 'User',
        [Parameter(Mandatory = $true)][string]$SamAccountName,
        [string]$Name,
        [string[]]$ProxyAddresses = @(),
        [string]$Mail,
        [string]$UserPrincipalName,
        [string]$ObjectGUID,
        [ValidateSet('AD', 'EXO')][string]$Directory = 'AD',
        [string]$RecipientTypeDetails,
        [switch]$IsDirSynced,
        [string]$TargetAddress,
        [string]$MailNickname,
        [string]$HomeMDB,
        [string]$MoveStatus,
        [switch]$AddressPolicyEnabled
    )

    if (-not $Name) { $Name = $SamAccountName }
    if (-not $ObjectGUID) { $ObjectGUID = [guid]::NewGuid().ToString() }
    if ($Directory -eq 'EXO' -and -not $RecipientTypeDetails) {
        $RecipientTypeDetails = switch ($Type) { 'Group' { 'MailUniversalDistributionGroup' } 'Contact' { 'MailContact' } default { 'UserMailbox' } }
    }
    if ($Directory -eq 'EXO' -and -not $Mail) {
        $primary = @($ProxyAddresses | Where-Object { $_ -cmatch '^SMTP:' })
        if ($primary.Count -gt 0) { $Mail = $primary[0].Substring(5) }
    }

    return [pscustomobject]@{
        Directory            = $Directory
        ObjectClass          = $Type.ToLowerInvariant()
        ObjectGUID           = $ObjectGUID
        sAMAccountName       = $SamAccountName
        Name                 = $Name
        DistinguishedName    = $(if ($Directory -eq 'EXO') { "EXO:$RecipientTypeDetails/$SamAccountName" } else { "CN=$Name,OU=Demo,DC=demo,DC=local" })
        mail                 = $(if ($Mail) { $Mail } else { $null })
        proxyAddresses       = [string[]]@($ProxyAddresses)
        UserPrincipalName    = $(if ($Type -eq 'User' -and $UserPrincipalName) { $UserPrincipalName } else { $null })
        RecipientTypeDetails = $(if ($RecipientTypeDetails) { $RecipientTypeDetails } else { '' })
        IsDirSynced          = [bool]$IsDirSynced
        targetAddress        = $(if ($TargetAddress) { $TargetAddress } else { $null })
        mailNickname         = $(if ($MailNickname) { $MailNickname } elseif ($Directory -eq 'AD' -and $Type -ne 'Contact') { $SamAccountName } else { $null })
        HomeMDB              = $(if ($HomeMDB) { $HomeMDB } else { $null })
        MoveStatus           = $(if ($MoveStatus) { $MoveStatus } else { $null })
        AddressPolicyEnabled = [bool]$AddressPolicyEnabled
    }
}

function Get-SmtpMigrationFakeObject {
    param([string]$ObjectGUID)
    Assert-MigFake
    foreach ($o in $script:Fake.Objects) {
        if (-not $ObjectGUID -or $o.ObjectGUID -eq $ObjectGUID) { Copy-MigFakeObject -InputObject $o }
    }
}

function Set-SmtpMigrationFakeFailure {
    # Makes the next write of the given kind ('Proxy', 'Upn', 'Target' or 'Type') to an object throw. Test helper.
    param([Parameter(Mandatory = $true)][string]$ObjectGUID, [ValidateSet('Proxy', 'Upn', 'Target', 'Type', 'Delete', 'Create')][string]$Stage = 'Proxy')
    Assert-MigFake
    $script:Fake.FailOn["$ObjectGUID|$Stage"] = $true
}

function Set-SmtpMigrationFakeObjectValue {
    # Changes an object behind the engine's back (simulates another admin). Test helper.
    param([Parameter(Mandatory = $true)][string]$ObjectGUID, [Parameter(Mandatory = $true)][string]$Property, $Value)
    $target = Get-MigFakeStoreObject -ObjectGUID $ObjectGUID
    $target.$Property = $Value
}

function Add-SmtpMigrationFakeGroupMember {
    # Puts an object in a group of the demo store (membership is kept by distinguished name). Test helper.
    param([Parameter(Mandatory = $true)][string]$GroupGUID, [Parameter(Mandatory = $true)][string]$MemberGUID)
    $member = Get-MigFakeStoreObject -ObjectGUID $MemberGUID
    Get-MigFakeStoreObject -ObjectGUID $GroupGUID | Out-Null
    if (-not $script:Fake.ContainsKey('Members')) { $script:Fake.Members = @{} }
    if (-not $script:Fake.Members.ContainsKey($GroupGUID)) { $script:Fake.Members[$GroupGUID] = New-Object System.Collections.Generic.List[string] }
    $script:Fake.Members[$GroupGUID].Add([string]$member.DistinguishedName)
}

function Add-SmtpMigrationFakeObject {
    param([Parameter(Mandatory = $true)]$InputObject)
    Assert-MigFake
    $script:Fake.Objects.Add((Copy-MigFakeObject -InputObject $InputObject))
}

function Assert-MigFake {
    if ($null -eq $script:Fake) { throw 'The demo directory is not active.' }
}

function Copy-MigFakeObject {
    param($InputObject)
    $h = [ordered]@{}
    foreach ($p in $InputObject.PSObject.Properties) {
        $v = $p.Value
        if ($v -is [array]) { $v = [string[]]@($v) }
        $h[$p.Name] = $v
    }
    return [pscustomobject]$h
}

function Get-MigFakeStoreObject {
    param([string]$ObjectGUID)
    Assert-MigFake
    foreach ($o in $script:Fake.Objects) {
        if ($o.ObjectGUID -eq $ObjectGUID) { return $o }
    }
    throw "Cannot find an object with identity '$ObjectGUID'."
}

function Get-MigFakeObjects {
    param([ValidateSet('AD', 'EXO')][string]$Directory)
    foreach ($o in $script:Fake.Objects) {
        if ((Get-MigString $o 'Directory') -eq $Directory) { $o }
    }
}

function Test-MigFakeFailure {
    param([string]$ObjectGUID, [string]$Stage)
    $key = "$ObjectGUID|$Stage"
    if ($script:Fake.FailOn.ContainsKey($key)) {
        $script:Fake.FailOn.Remove($key)
        throw "Simulated write failure ($Stage)."
    }
}

# =============================================================================
# LDAP helpers (AD back-end)
# =============================================================================

function Escape-MigLdapValue {
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$Value)
    $escaped = $Value.Replace('\', '\5c')
    $escaped = $escaped.Replace('*', '\2a')
    $escaped = $escaped.Replace('(', '\28')
    $escaped = $escaped.Replace(')', '\29')
    $escaped = $escaped.Replace([string][char]0, '\00')
    return $escaped
}

function Get-MigLdapFilter {
    # Pure function: builds the LDAP filter for a lookup. Unit-tested.
    param(
        [Parameter(Mandatory = $true)][ValidateSet('User', 'Group', 'Owner', 'OldDomain')][string]$Kind,
        [string]$By,
        [Parameter(Mandatory = $true)][string]$Value
    )

    $v = Escape-MigLdapValue -Value $Value
    switch ($Kind) {
        'User' {
            $attr = switch ($By) { 'SamAccountName' { 'sAMAccountName' } 'Name' { 'name' } 'mail' { 'mail' } 'UserPrincipalName' { 'userPrincipalName' } 'UserPrincipalNamePrefix' { 'userPrincipalName' } default { throw "Unknown lookup '$By'." } }
            $clause = $(if ($By -eq 'UserPrincipalNamePrefix') { "(userPrincipalName=$v@*)" } else { "($attr=$v)" })
            return "(&(objectCategory=person)(objectClass=user)$clause)"
        }
        'Group' {
            $attr = switch ($By) { 'SamAccountName' { 'sAMAccountName' } 'Name' { 'name' } 'mail' { 'mail' } default { throw "Unknown lookup '$By'." } }
            return "(&(objectClass=group)($attr=$v))"
        }
        'Owner' {
            return "(|(proxyAddresses=smtp:$v)(mail=$v)(userPrincipalName=$v))"
        }
        'OldDomain' {
            # Any user or group holding an address on the domain (primary filtered afterwards).
            return "(&(|(&(objectCategory=person)(objectClass=user))(objectClass=group))(proxyAddresses=smtp:*@$v))"
        }
    }
}

function New-MigDirectoryEntry {
    param([Parameter(Mandatory = $true)][string]$Path)
    $auth = [System.DirectoryServices.AuthenticationTypes]::Secure -bor [System.DirectoryServices.AuthenticationTypes]::Signing -bor [System.DirectoryServices.AuthenticationTypes]::Sealing
    if ($script:Ad.UserName) {
        return New-Object System.DirectoryServices.DirectoryEntry($Path, $script:Ad.UserName, $script:Ad.Password, $auth)
    }
    return New-Object System.DirectoryServices.DirectoryEntry($Path, $null, $null, $auth)
}

function Get-MigAdClass {
    param($ObjectClassValues)
    $classes = @($ObjectClassValues | ForEach-Object { ([string]$_).ToLowerInvariant() })
    if ($classes -contains 'computer') { return 'computer' }
    if ($classes -contains 'group') { return 'group' }
    if ($classes -contains 'contact') { return 'contact' }
    if ($classes -contains 'user') { return 'user' }
    if ($classes.Count -gt 0) { return $classes[-1] }
    return 'other'
}

function ConvertFrom-MigLdapValues {
    # Turns an LDAP property collection (SearchResult or DirectoryEntry) into a normalized object.
    param([Parameter(Mandatory = $true)][scriptblock]$Get)

    $guidBytes = @(& $Get 'objectGUID')
    $guid = ''
    # A byte[] written to the pipeline is unrolled into single bytes, so accept either shape.
    if ($guidBytes.Count -gt 0 -and $guidBytes[0] -is [byte[]]) { $guidBytes = @($guidBytes[0]) }
    if ($guidBytes.Count -eq 16) { $guid = (New-Object System.Guid -ArgumentList (, [byte[]]$guidBytes)).ToString() }

    $first = {
        param($Name)
        $values = @(& $Get $Name)
        if ($values.Count -gt 0 -and $null -ne $values[0]) { return [string]$values[0] }
        return $null
    }

    $typeValues = @(& $Get 'msExchRecipientTypeDetails')
    $typeNumber = $null
    if ($typeValues.Count -gt 0 -and $null -ne $typeValues[0]) { $typeNumber = ConvertFrom-MigLargeInteger -Value $typeValues[0] }
    $recipientType = ''
    if ($null -ne $typeNumber) {
        $recipientType = $(if ($script:AdRecipientTypes.ContainsKey([string]$typeNumber)) { $script:AdRecipientTypes[[string]$typeNumber] } else { "Type $typeNumber" })
    }
    $excluded = @(& $Get 'msExchPoliciesExcluded' | ForEach-Object { [string]$_ })
    $moveValues = @(& $Get 'msExchMailboxMoveStatus')
    $moveStatus = $null
    if ($moveValues.Count -gt 0 -and $null -ne $moveValues[0] -and [string]$moveValues[0] -ne '0') { $moveStatus = [string]$moveValues[0] }

    return [pscustomobject]@{
        Directory            = 'AD'
        ObjectClass          = Get-MigAdClass -ObjectClassValues @(& $Get 'objectClass')
        ObjectGUID           = $guid
        sAMAccountName       = & $first 'sAMAccountName'
        Name                 = & $first 'name'
        DistinguishedName    = & $first 'distinguishedName'
        mail                 = & $first 'mail'
        proxyAddresses       = [string[]]@(& $Get 'proxyAddresses' | ForEach-Object { [string]$_ })
        UserPrincipalName    = & $first 'userPrincipalName'
        RecipientTypeDetails = $recipientType
        IsDirSynced          = $false
        targetAddress        = & $first 'targetAddress'
        mailNickname         = & $first 'mailNickname'
        HomeMDB              = & $first 'homeMDB'
        MoveStatus           = $moveStatus
        AddressPolicyEnabled = ($null -ne $typeNumber) -and -not ($excluded -icontains $script:PolicyExcludedGuid)
    }
}

function ConvertFrom-MigLargeInteger {
    # LDAP "large integer" values come back as Int64 from a search but as a COM
    # IADsLargeInteger from a DirectoryEntry. Returns an Int64 (or $null).
    param($Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [long] -or $Value -is [int]) { return [long]$Value }
    if ($Value -is [string]) { $n = 0L; if ([long]::TryParse($Value, [ref]$n)) { return $n }; return $null }
    try {
        $high = [long]$Value.GetType().InvokeMember('HighPart', [System.Reflection.BindingFlags]::GetProperty, $null, $Value, $null)
        $low = [long]$Value.GetType().InvokeMember('LowPart', [System.Reflection.BindingFlags]::GetProperty, $null, $Value, $null)
        if ($low -lt 0) { $low += 4294967296 }
        return ($high * 4294967296) + $low
    }
    catch { return $null }
}

function Invoke-MigLdapSearch {
    param([Parameter(Mandatory = $true)][string]$Filter, [string]$Server, [string]$SearchBase, [int]$SizeLimit = 0, [string[]]$ExtraProperties)

    if (-not $Server) { $Server = $script:Ad.Server }
    if (-not $SearchBase) { $SearchBase = $script:Ad.DomainDN }

    $root = New-MigDirectoryEntry -Path "LDAP://$Server/$SearchBase"
    $searcher = New-Object System.DirectoryServices.DirectorySearcher($root)
    $searcher.Filter = $Filter
    $searcher.SearchScope = [System.DirectoryServices.SearchScope]::Subtree
    $searcher.PageSize = 500
    if ($SizeLimit -gt 0) { $searcher.SizeLimit = $SizeLimit }
    foreach ($p in (Get-MigAdPropertyList)) { [void]$searcher.PropertiesToLoad.Add($p) }
    foreach ($p in @($ExtraProperties)) { if ($p) { [void]$searcher.PropertiesToLoad.Add($p) } }

    $results = $null
    try {
        $results = $searcher.FindAll()
        foreach ($r in $results) {
            $props = $r.Properties
            $getter = { param($n) $key = $n.ToLowerInvariant(); if ($props.Contains($key)) { foreach ($x in $props[$key]) { $x } } }.GetNewClosure()
            $converted = ConvertFrom-MigLdapValues -Get $getter
            if ($ExtraProperties) {
                # Reports: first value of each extra attribute, keyed by lowercase name.
                $extra = @{}
                foreach ($p in $ExtraProperties) {
                    $key = $p.ToLowerInvariant()
                    if ($props.Contains($key) -and $props[$key].Count -gt 0) { $extra[$key] = $props[$key][0] }
                }
                $converted | Add-Member -NotePropertyName Extra -NotePropertyValue $extra
            }
            $converted
        }
    }
    finally {
        if ($results) { $results.Dispose() }
        $searcher.Dispose()
        $root.Dispose()
    }
}

function Get-MigAdEntryByGuid {
    param([Parameter(Mandatory = $true)][string]$ObjectGUID)
    $entry = New-MigDirectoryEntry -Path "LDAP://$($script:Ad.Server)/<GUID=$ObjectGUID>"
    try {
        $entry.psbase.RefreshCache((Get-MigAdPropertyList))
    }
    catch {
        $entry.Dispose()
        throw "Cannot find an object with identity '$ObjectGUID' on $($script:Ad.Server): $($_.Exception.Message)"
    }
    return $entry
}

# =============================================================================
# EXO helpers
# =============================================================================

function Get-MigCloudClass {
    param([string]$RecipientTypeDetails)
    if ($script:CloudGroupTypes -contains $RecipientTypeDetails -or $RecipientTypeDetails -eq 'GroupMailbox') { return 'group' }
    if ($RecipientTypeDetails -like '*Contact*') { return 'contact' }
    if ($script:CloudMailboxTypes -contains $RecipientTypeDetails -or $RecipientTypeDetails -eq 'MailUser' -or $RecipientTypeDetails -like '*User*') { return 'user' }
    return 'other'
}

function ConvertFrom-MigCloudRecipient {
    param([Parameter(Mandatory = $true)]$Recipient, [string]$UserPrincipalName)
    $type = Get-MigString $Recipient 'RecipientTypeDetails'
    return [pscustomobject]@{
        Directory            = 'EXO'
        ObjectClass          = Get-MigCloudClass -RecipientTypeDetails $type
        ObjectGUID           = Get-MigString $Recipient 'Guid'
        sAMAccountName       = Get-MigString $Recipient 'Alias'
        Name                 = $(if (Get-MigString $Recipient 'DisplayName') { Get-MigString $Recipient 'DisplayName' } else { Get-MigString $Recipient 'Name' })
        DistinguishedName    = "EXO:$type/$(Get-MigString $Recipient 'Alias')"
        mail                 = Get-MigString $Recipient 'PrimarySmtpAddress'
        proxyAddresses       = [string[]]@(@(Get-MigProp $Recipient 'EmailAddresses') | Where-Object { $_ } | ForEach-Object { [string]$_ })
        UserPrincipalName    = $(if ($UserPrincipalName) { $UserPrincipalName } else { $null })
        RecipientTypeDetails = $type
        IsDirSynced          = [bool](Get-MigProp $Recipient 'IsDirSynced')
    }
}

function ConvertTo-MigOpathValue {
    param([string]$Value)
    return $Value.Replace("'", "''")
}

function Get-MigCloudUpn {
    param([string]$Identity, [string]$RecipientTypeDetails)
    if ((Get-MigCloudClass -RecipientTypeDetails $RecipientTypeDetails) -ne 'user') { return $null }
    # A failed read must surface as an error. Returning "no sign-in name" here would let a run
    # change a sign-in name that was never saved in the backup.
    return [string](Get-User -Identity $Identity -ErrorAction Stop).UserPrincipalName
}

function Get-MigCloudSetCommand {
    param([string]$RecipientTypeDetails)
    if ($script:CloudMailboxTypes -contains $RecipientTypeDetails) { return @{ Command = 'Set-Mailbox'; PrimaryParam = 'WindowsEmailAddress'; Extra = @{} } }
    if ($RecipientTypeDetails -eq 'MailUser') { return @{ Command = 'Set-MailUser'; PrimaryParam = 'PrimarySmtpAddress'; Extra = @{} } }
    if ($script:CloudGroupTypes -contains $RecipientTypeDetails) { return @{ Command = 'Set-DistributionGroup'; PrimaryParam = 'PrimarySmtpAddress'; Extra = @{ BypassSecurityGroupManagerCheck = $true } } }
    if ($RecipientTypeDetails -eq 'GroupMailbox') { return @{ Command = 'Set-UnifiedGroup'; PrimaryParam = 'PrimarySmtpAddress'; Extra = @{} } }
    if ($RecipientTypeDetails -eq 'MailContact') { return @{ Command = 'Set-MailContact'; PrimaryParam = 'PrimarySmtpAddress'; Extra = @{} } }
    throw "Recipient type '$RecipientTypeDetails' is not supported."
}

# =============================================================================
# Adapter functions used by the engine
# =============================================================================

function Find-MigUser {
    param(
        [Parameter(Mandatory = $true)][ValidateSet('SamAccountName', 'Name', 'mail', 'UserPrincipalName', 'UserPrincipalNamePrefix')][string]$By,
        [Parameter(Mandatory = $true)][string]$Value
    )
    Assert-MigConnected -Directory AD

    if ($script:Fake) {
        foreach ($o in @(Get-MigFakeObjects -Directory AD)) {
            if ($o.ObjectClass -ne 'user') { continue }
            if ($By -eq 'UserPrincipalNamePrefix') { $hit = (Get-MigString $o 'UserPrincipalName').StartsWith("$Value@", [System.StringComparison]::OrdinalIgnoreCase) }
            else { $hit = (Get-MigString $o $By) -ieq $Value }
            if ($hit) { Copy-MigFakeObject -InputObject $o }
        }
        return
    }

    Invoke-MigLdapSearch -Filter (Get-MigLdapFilter -Kind User -By $By -Value $Value)
}

function Find-MigGroup {
    param(
        [Parameter(Mandatory = $true)][ValidateSet('SamAccountName', 'Name', 'mail')][string]$By,
        [Parameter(Mandatory = $true)][string]$Value
    )
    Assert-MigConnected -Directory AD

    if ($script:Fake) {
        foreach ($o in @(Get-MigFakeObjects -Directory AD)) {
            if ($o.ObjectClass -eq 'group' -and (Get-MigString $o $By) -ieq $Value) { Copy-MigFakeObject -InputObject $o }
        }
        return
    }

    Invoke-MigLdapSearch -Filter (Get-MigLdapFilter -Kind Group -By $By -Value $Value)
}

function Find-MigCloudRecipient {
    # Cloud lookup by email address (any proxy) or by alias / name / display name.
    param(
        [Parameter(Mandatory = $true)][ValidateSet('Address', 'Name')][string]$By,
        [Parameter(Mandatory = $true)][string]$Value
    )
    Assert-MigConnected -Directory EXO

    if ($script:Fake) {
        foreach ($o in @(Get-MigFakeObjects -Directory EXO)) {
            if ($By -eq 'Address') { $hit = @(Get-MigProxyList -AdObject $o) -icontains "smtp:$Value" }
            else { $hit = ((Get-MigString $o 'sAMAccountName') -ieq $Value) -or ((Get-MigString $o 'Name') -ieq $Value) }
            if ($hit) { Copy-MigFakeObject -InputObject $o }
        }
        return
    }

    $v = ConvertTo-MigOpathValue $Value
    $filter = $(if ($By -eq 'Address') { "EmailAddresses -eq 'smtp:$v'" } else { "Alias -eq '$v' -or Name -eq '$v' -or DisplayName -eq '$v'" })
    foreach ($r in @(Get-EXORecipient -Filter $filter -Properties IsDirSynced -ResultSize 50 -ErrorAction Stop)) {
        $type = Get-MigString $r 'RecipientTypeDetails'
        ConvertFrom-MigCloudRecipient -Recipient $r -UserPrincipalName (Get-MigCloudUpn -Identity (Get-MigString $r 'Guid') -RecipientTypeDetails $type)
    }
}

function Find-MigAddressOwner {
    # Emits every object already using the address as a proxy address, mail value or UPN
    # (Entra ID treats proxy addresses and UPNs as one uniqueness space).
    param(
        [Parameter(Mandatory = $true)][string]$Address,
        [ValidateSet('AD', 'EXO')][string]$Directory = 'AD'
    )
    Assert-MigConnected -Directory $Directory

    if ($script:Fake) {
        foreach ($o in @(Get-MigFakeObjects -Directory $Directory)) {
            $hit = (@(Get-MigProxyList -AdObject $o) -icontains "smtp:$Address") -or
                   ((Get-MigString $o 'mail') -ieq $Address) -or
                   ((Get-MigString $o 'UserPrincipalName') -ieq $Address)
            if ($hit) { Copy-MigFakeObject -InputObject $o }
        }
        return
    }

    if ($Directory -eq 'AD') {
        Invoke-MigLdapSearch -Filter (Get-MigLdapFilter -Kind Owner -Value $Address) -Server $script:Ad.ConflictServer -SearchBase $script:Ad.ConflictSearchBase
        return
    }

    $v = ConvertTo-MigOpathValue $Address
    $seen = @{}
    foreach ($r in @(Get-EXORecipient -Filter "EmailAddresses -eq 'smtp:$v'" -Properties IsDirSynced -ResultSize 50 -ErrorAction Stop)) {
        $seen[(Get-MigString $r 'Guid')] = $true
        ConvertFrom-MigCloudRecipient -Recipient $r
    }
    foreach ($u in @(Get-User -Filter "UserPrincipalName -eq '$v'" -ResultSize 50 -ErrorAction Stop)) {
        $g = Get-MigString $u 'Guid'
        if ($seen.ContainsKey($g)) { continue }
        [pscustomobject]@{
            Directory = 'EXO'; ObjectClass = 'user'; ObjectGUID = $g; sAMAccountName = ''; Name = Get-MigString $u 'DisplayName'
            DistinguishedName = "EXO:User/$(Get-MigString $u 'UserPrincipalName')"; mail = $null; proxyAddresses = [string[]]@()
            UserPrincipalName = Get-MigString $u 'UserPrincipalName'; RecipientTypeDetails = Get-MigString $u 'RecipientTypeDetails'
            IsDirSynced = [bool](Get-MigProp $u 'IsDirSynced')
        }
    }
}

function Get-MigObject {
    param(
        [Parameter(Mandatory = $true)][string]$ObjectGUID,
        [ValidateSet('AD', 'EXO')][string]$Directory = 'AD'
    )
    Assert-MigConnected -Directory $Directory

    if ($script:Fake) { return (Copy-MigFakeObject -InputObject (Get-MigFakeStoreObject -ObjectGUID $ObjectGUID)) }

    if ($Directory -eq 'AD') {
        $entry = Get-MigAdEntryByGuid -ObjectGUID $ObjectGUID
        try {
            $props = $entry.psbase.Properties
            $getter = { param($n) if ($props.Contains($n)) { foreach ($x in $props[$n]) { $x } } }.GetNewClosure()
            return (ConvertFrom-MigLdapValues -Get $getter)
        }
        finally { $entry.Dispose() }
    }

    $r = Get-EXORecipient -Identity $ObjectGUID -Properties IsDirSynced -ErrorAction Stop
    $type = Get-MigString $r 'RecipientTypeDetails'
    return (ConvertFrom-MigCloudRecipient -Recipient $r -UserPrincipalName (Get-MigCloudUpn -Identity $ObjectGUID -RecipientTypeDetails $type))
}

function Set-MigProxyAndMail {
    <#
        AD:  replaces proxyAddresses and mail with exactly the given values.
        EXO: makes the SMTP addresses match the given list (adds first, then sets
             the primary, then removes), leaving non-SMTP addresses alone.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$ObjectGUID,
        [ValidateSet('AD', 'EXO')][string]$Directory = 'AD',
        [AllowEmptyCollection()][string[]]$ProxyAddresses,
        [AllowEmptyString()][AllowNull()][string]$Mail
    )
    Assert-MigConnected -Directory $Directory
    $target = [string[]]@($ProxyAddresses | Where-Object { -not [string]::IsNullOrWhiteSpace($_) })

    if ($script:Fake) {
        Test-MigFakeFailure -ObjectGUID $ObjectGUID -Stage Proxy
        $o = Get-MigFakeStoreObject -ObjectGUID $ObjectGUID
        if ($Directory -eq 'EXO') {
            $keep = @(Get-MigProxyList -AdObject $o | Where-Object { $_ -inotmatch '^smtp:' })
            $o.proxyAddresses = [string[]]@($keep + @($target | Where-Object { $_ -imatch '^smtp:' }))
            $primary = @($target | Where-Object { $_ -cmatch '^SMTP:' })
            $o.mail = $(if ($primary.Count -gt 0) { $primary[0].Substring(5) } else { $null })
        }
        else {
            $o.proxyAddresses = $target
            $o.mail = $(if ([string]::IsNullOrWhiteSpace($Mail)) { $null } else { $Mail })
        }
        $script:Fake.WriteCount++
        return
    }

    if ($Directory -eq 'AD') {
        $entry = Get-MigAdEntryByGuid -ObjectGUID $ObjectGUID
        try {
            # One replace per attribute, sent together. An attribute that is already empty is not
            # cleared again, because some domain controllers reject removing a missing attribute.
            $proxyProp = $entry.psbase.Properties['proxyAddresses']
            if ($target.Count -gt 0) { $proxyProp.Value = [object[]]$target }
            elseif ($proxyProp.Count -gt 0) { $proxyProp.Clear() }
            $mailProp = $entry.psbase.Properties['mail']
            if (-not [string]::IsNullOrWhiteSpace($Mail)) { $mailProp.Value = $Mail }
            elseif ($mailProp.Count -gt 0) { $mailProp.Clear() }
            $entry.psbase.CommitChanges()
        }
        finally { $entry.Dispose() }
        return
    }

    # Exchange Online
    $current = Get-MigObject -ObjectGUID $ObjectGUID -Directory EXO
    $cmd = Get-MigCloudSetCommand -RecipientTypeDetails $current.RecipientTypeDetails
    $currentSmtp = @(Get-MigProxyList -AdObject $current | Where-Object { $_ -imatch '^smtp:' } | ForEach-Object { $_.Substring(5) })
    $targetSmtp = @($target | Where-Object { $_ -imatch '^smtp:' } | ForEach-Object { $_.Substring(5) })
    $targetPrimary = @($target | Where-Object { $_ -cmatch '^SMTP:' } | ForEach-Object { $_.Substring(5) })
    if ($targetPrimary.Count -ne 1) { throw 'The target address list must contain exactly one primary SMTP address.' }

    $adds = @($targetSmtp | Where-Object { $currentSmtp -inotcontains $_ } | ForEach-Object { "smtp:$_" })
    $removes = @($currentSmtp | Where-Object { $targetSmtp -inotcontains $_ } | ForEach-Object { "smtp:$_" })

    if ($adds.Count -gt 0) {
        $splat = @{ Identity = $ObjectGUID; EmailAddresses = @{ Add = $adds }; ErrorAction = 'Stop'; Confirm = $false } + $cmd.Extra
        & $cmd.Command @splat
    }
    if ($current.mail -cne $targetPrimary[0]) {
        $splat = @{ Identity = $ObjectGUID; ErrorAction = 'Stop'; Confirm = $false } + $cmd.Extra
        $splat[$cmd.PrimaryParam] = $targetPrimary[0]
        & $cmd.Command @splat
    }
    if ($removes.Count -gt 0) {
        $splat = @{ Identity = $ObjectGUID; EmailAddresses = @{ Remove = $removes }; ErrorAction = 'Stop'; Confirm = $false } + $cmd.Extra
        & $cmd.Command @splat
    }
}

function Set-MigUpn {
    param(
        [Parameter(Mandatory = $true)][string]$ObjectGUID,
        # Empty clears the sign-in name (AD only; used when undoing a run on an account that had none).
        [Parameter(Mandatory = $true)][AllowEmptyString()][AllowNull()][string]$UserPrincipalName,
        [ValidateSet('AD', 'EXO')][string]$Directory = 'AD'
    )
    Assert-MigConnected -Directory $Directory
    $clear = [string]::IsNullOrWhiteSpace($UserPrincipalName)
    if ($clear -and $Directory -ne 'AD') { throw 'A sign-in name (UPN) cannot be cleared in Exchange Online.' }

    if ($script:Fake) {
        Test-MigFakeFailure -ObjectGUID $ObjectGUID -Stage Upn
        (Get-MigFakeStoreObject -ObjectGUID $ObjectGUID).UserPrincipalName = $(if ($clear) { $null } else { $UserPrincipalName })
        $script:Fake.WriteCount++
        return
    }

    if ($Directory -eq 'AD') {
        $entry = Get-MigAdEntryByGuid -ObjectGUID $ObjectGUID
        try {
            $upnProp = $entry.psbase.Properties['userPrincipalName']
            if (-not $clear) { $upnProp.Value = $UserPrincipalName }
            elseif ($upnProp.Count -gt 0) { $upnProp.Clear() }
            $entry.psbase.CommitChanges()
        }
        finally { $entry.Dispose() }
        return
    }

    $current = Get-MigObject -ObjectGUID $ObjectGUID -Directory EXO
    if ($current.RecipientTypeDetails -eq 'MailUser') {
        Set-MailUser -Identity $ObjectGUID -MicrosoftOnlineServicesID $UserPrincipalName -ErrorAction Stop -Confirm:$false
    }
    elseif ($script:CloudMailboxTypes -contains $current.RecipientTypeDetails) {
        Set-Mailbox -Identity $ObjectGUID -MicrosoftOnlineServicesID $UserPrincipalName -ErrorAction Stop -Confirm:$false
    }
    else {
        throw "UPN changes are not supported for $($current.RecipientTypeDetails)."
    }
}

function Set-MigTargetAddress {
    # AD only: sets targetAddress to the given value, or clears it when the value is empty.
    param(
        [Parameter(Mandatory = $true)][string]$ObjectGUID,
        [AllowEmptyString()][AllowNull()][string]$TargetAddress
    )
    Assert-MigConnected -Directory AD

    if ($script:Fake) {
        Test-MigFakeFailure -ObjectGUID $ObjectGUID -Stage Target
        (Get-MigFakeStoreObject -ObjectGUID $ObjectGUID).targetAddress = $(if ([string]::IsNullOrWhiteSpace($TargetAddress)) { $null } else { $TargetAddress })
        $script:Fake.WriteCount++
        return
    }

    if (-not ($script:Ad.ExtraProperties -contains 'targetAddress')) {
        throw 'This forest has no Exchange attributes (targetAddress), so mail routing cannot be changed here.'
    }
    $entry = Get-MigAdEntryByGuid -ObjectGUID $ObjectGUID
    try {
        $prop = $entry.psbase.Properties['targetAddress']
        if (-not [string]::IsNullOrWhiteSpace($TargetAddress)) { $prop.Value = $TargetAddress }
        elseif ($prop.Count -gt 0) { $prop.Clear() }
        $entry.psbase.CommitChanges()
    }
    finally { $entry.Dispose() }
}

# =============================================================================
# Contacts (1.2.0: delete a duplicate contact from How to fix, and make it again on undo)
# =============================================================================

$script:AdContactProperties = @('name', 'distinguishedName', 'displayName', 'givenName', 'sn', 'description', 'mail', 'proxyAddresses', 'memberOf', 'objectClass')
$script:AdContactExchangeProperties = @('mailNickname', 'targetAddress', 'legacyExchangeDN', 'msExchHideFromAddressLists')

function Split-MigDistinguishedName {
    # Pure: 'CN=Ben\, External,OU=X,DC=y' -> Rdn 'CN=Ben\, External', Parent 'OU=X,DC=y'.
    param([Parameter(Mandatory = $true)][string]$DistinguishedName)
    $i = 0
    while ($i -lt $DistinguishedName.Length) {
        $c = $DistinguishedName[$i]
        if ($c -eq '\') { $i += 2; continue }
        if ($c -eq ',') { return [pscustomobject]@{ Rdn = $DistinguishedName.Substring(0, $i); Parent = $DistinguishedName.Substring($i + 1) } }
        $i++
    }
    return [pscustomobject]@{ Rdn = $DistinguishedName; Parent = '' }
}

function Get-MigFakeGroupsOf {
    param([string]$DistinguishedName)
    if (-not $script:Fake.ContainsKey('Members')) { return }
    foreach ($g in @($script:Fake.Members.Keys)) {
        if ($script:Fake.Members[$g] -contains $DistinguishedName) {
            $group = $null
            foreach ($o in $script:Fake.Objects) { if ($o.ObjectGUID -eq $g) { $group = $o } }
            if ($group) { [pscustomobject]@{ Name = [string]$group.Name; DistinguishedName = [string]$group.DistinguishedName; ObjectGUID = [string]$g } }
        }
    }
}

function Get-MigContactGroups {
    # The groups a contact is a direct member of: Name, DistinguishedName, ObjectGUID (EXO: Guid). Read-only.
    param([Parameter(Mandatory = $true)][string]$ObjectGUID, [ValidateSet('AD', 'EXO')][string]$Directory = 'AD', [string]$DistinguishedName)
    Assert-MigConnected -Directory $Directory
    if ($script:Fake) {
        if (-not $DistinguishedName) { $DistinguishedName = [string](Get-MigFakeStoreObject -ObjectGUID $ObjectGUID).DistinguishedName }
        Get-MigFakeGroupsOf -DistinguishedName $DistinguishedName
        return
    }
    if ($Directory -eq 'AD') {
        $entry = Get-MigAdEntryByGuid -ObjectGUID $ObjectGUID
        try {
            $entry.psbase.RefreshCache([string[]]@('memberOf'))
            foreach ($dn in @($entry.psbase.Properties['memberOf'] | ForEach-Object { [string]$_ })) {
                [pscustomobject]@{ Name = ((Split-MigDistinguishedName -DistinguishedName $dn).Rdn -replace '^CN=', '' -replace '\\(.)', '$1'); DistinguishedName = $dn; ObjectGUID = '' }
            }
        }
        finally { $entry.Dispose() }
        return
    }
    $contact = Get-MailContact -Identity $ObjectGUID -ErrorAction Stop
    $dn = ConvertTo-MigOpathValue ([string]$contact.DistinguishedName)
    foreach ($g in @(Get-Recipient -Filter "Members -eq '$dn'" -ResultSize Unlimited -ErrorAction Stop)) {
        [pscustomobject]@{ Name = $(if (Get-MigString $g 'DisplayName') { Get-MigString $g 'DisplayName' } else { Get-MigString $g 'Name' }); DistinguishedName = Get-MigString $g 'DistinguishedName'; ObjectGUID = Get-MigString $g 'Guid' }
    }
}

function Get-MigContactSnapshot {
    # Everything needed to make a deleted contact again. Read-only. Goes into PreChange-Backup.json.
    param([Parameter(Mandatory = $true)][string]$ObjectGUID, [ValidateSet('AD', 'EXO')][string]$Directory = 'AD')
    Assert-MigConnected -Directory $Directory

    if ($script:Fake) {
        $o = Copy-MigFakeObject -InputObject (Get-MigFakeStoreObject -ObjectGUID $ObjectGUID)
        if ((Get-MigString $o 'ObjectClass') -ne 'contact') { throw 'It is not a contact.' }
        return [pscustomobject]@{ Directory = $Directory; Source = 'Demo'; Object = $o; Groups = @(Get-MigFakeGroupsOf -DistinguishedName ([string]$o.DistinguishedName)) }
    }

    if ($Directory -eq 'AD') {
        $entry = Get-MigAdEntryByGuid -ObjectGUID $ObjectGUID
        try {
            $entry.psbase.RefreshCache([string[]]$script:AdContactProperties)
            if ($script:Ad.ExtraProperties -contains 'targetAddress') { try { $entry.psbase.RefreshCache([string[]]$script:AdContactExchangeProperties) } catch { } }
            $props = $entry.psbase.Properties
            $one = { param($n) if ($props.Contains($n) -and $props[$n].Count -gt 0) { [string]$props[$n][0] } else { '' } }
            if (-not (@($props['objectClass'] | ForEach-Object { [string]$_ }) -icontains 'contact')) { throw 'It is not a contact.' }
            $dn = & $one 'distinguishedName'
            $parts = Split-MigDistinguishedName -DistinguishedName $dn
            $groups = @(foreach ($g in @($props['memberOf'] | ForEach-Object { [string]$_ })) { [pscustomobject]@{ Name = ((Split-MigDistinguishedName -DistinguishedName $g).Rdn -replace '^CN=', '' -replace '\\(.)', '$1'); DistinguishedName = $g; ObjectGUID = '' } })
            return [pscustomobject]@{
                Directory = 'AD'; Source = 'ActiveDirectory'; Rdn = $parts.Rdn; ParentDN = $parts.Parent; DistinguishedName = $dn
                DisplayName = & $one 'displayName'; GivenName = & $one 'givenName'; Surname = & $one 'sn'; Description = & $one 'description'
                Mail = & $one 'mail'; MailNickname = & $one 'mailNickname'; TargetAddress = & $one 'targetAddress'; LegacyExchangeDN = & $one 'legacyExchangeDN'
                HideFromAddressLists = & $one 'msExchHideFromAddressLists'
                ProxyAddresses = [string[]]@($props['proxyAddresses'] | ForEach-Object { [string]$_ })
                Groups = $groups
            }
        }
        finally { $entry.Dispose() }
    }

    $c = Get-MailContact -Identity $ObjectGUID -ErrorAction Stop
    return [pscustomobject]@{
        Directory = 'EXO'; Source = 'ExchangeOnline'; Name = [string]$c.Name; DisplayName = [string]$c.DisplayName; Alias = [string]$c.Alias
        ExternalEmailAddress = ([string]$c.ExternalEmailAddress -replace '^(?i)smtp:', ''); LegacyExchangeDN = [string]$c.LegacyExchangeDN
        HiddenFromAddressListsEnabled = [bool]$c.HiddenFromAddressListsEnabled; DistinguishedName = [string]$c.DistinguishedName
        ProxyAddresses = [string[]]@(@($c.EmailAddresses) | Where-Object { $_ } | ForEach-Object { [string]$_ })
        Groups = @(Get-MigContactGroups -ObjectGUID $ObjectGUID -Directory EXO)
    }
}

function Remove-MigContact {
    # Deletes one contact. The caller has saved its snapshot and re-checked it first.
    param([Parameter(Mandatory = $true)][string]$ObjectGUID, [ValidateSet('AD', 'EXO')][string]$Directory = 'AD')
    Assert-MigConnected -Directory $Directory

    if ($script:Fake) {
        Test-MigFakeFailure -ObjectGUID $ObjectGUID -Stage Delete
        $o = Get-MigFakeStoreObject -ObjectGUID $ObjectGUID
        if ((Get-MigString $o 'ObjectClass') -ne 'contact') { throw 'It is not a contact.' }
        if ($script:Fake.ContainsKey('Members')) { foreach ($g in @($script:Fake.Members.Keys)) { [void]$script:Fake.Members[$g].Remove([string]$o.DistinguishedName) } }
        [void]$script:Fake.Objects.Remove($o)
        $script:Fake.WriteCount++
        return
    }

    if ($Directory -eq 'AD') {
        $entry = Get-MigAdEntryByGuid -ObjectGUID $ObjectGUID
        try {
            $entry.psbase.RefreshCache([string[]]@('objectClass'))
            if (-not (@($entry.psbase.Properties['objectClass'] | ForEach-Object { [string]$_ }) -icontains 'contact')) { throw 'It is not a contact.' }
            $entry.psbase.DeleteTree()
        }
        finally { $entry.Dispose() }
        return
    }

    Remove-MailContact -Identity $ObjectGUID -Confirm:$false -ErrorAction Stop
}

function New-MigContact {
    <#
        Makes a contact again from Get-MigContactSnapshot. The new contact has a new object ID.
        Returns ObjectGUID and GroupsFailed (groups it could not be put back in).
    #>
    param([Parameter(Mandatory = $true)]$Contact, [ValidateSet('AD', 'EXO')][string]$Directory = 'AD')
    Assert-MigConnected -Directory $Directory
    $failed = New-Object System.Collections.Generic.List[string]

    if ($script:Fake) {
        $src = Get-MigProp $Contact 'Object'
        if ($null -eq $src) { throw 'The backup does not hold the contact.' }
        $newGuid = [guid]::NewGuid().ToString()
        Test-MigFakeFailure -ObjectGUID ([string](Get-MigProp $src 'ObjectGUID')) -Stage Create
        $h = [ordered]@{}
        foreach ($p in $src.PSObject.Properties) { $h[$p.Name] = $p.Value }
        $h['ObjectGUID'] = $newGuid
        $h['proxyAddresses'] = [string[]]@(@($h['proxyAddresses']) | Where-Object { $_ } | ForEach-Object { [string]$_ })
        $script:Fake.Objects.Add([pscustomobject]$h)
        $script:Fake.WriteCount++
        foreach ($g in @(Get-MigProp $Contact 'Groups')) {
            if ($null -eq $g) { continue }
            try { Add-SmtpMigrationFakeGroupMember -GroupGUID ([string](Get-MigProp $g 'ObjectGUID')) -MemberGUID $newGuid }
            catch { $failed.Add([string](Get-MigProp $g 'Name')) }
        }
        return [pscustomobject]@{ ObjectGUID = $newGuid; GroupsFailed = $failed.ToArray() }
    }

    $proxies = [string[]]@(@(Get-MigProp $Contact 'ProxyAddresses') | Where-Object { $_ } | ForEach-Object { [string]$_ })
    $legacy = Get-MigString $Contact 'LegacyExchangeDN'
    # The old internal address keeps replies to old messages working, so it comes back as an X500 address.
    if ($legacy -and -not (@($proxies) -icontains "X500:$legacy")) { $proxies = [string[]]@($proxies + "X500:$legacy") }

    if ($Directory -eq 'AD') {
        $parentDn = Get-MigString $Contact 'ParentDN'
        $rdn = Get-MigString $Contact 'Rdn'
        if (-not $parentDn -or -not $rdn) { throw 'The backup does not say where the contact was.' }
        $parent = New-MigDirectoryEntry -Path "LDAP://$($script:Ad.Server)/$parentDn"
        try {
            $child = $parent.psbase.Children.Add($rdn, 'contact')
            try {
                $set = { param($n, $v) if (-not [string]::IsNullOrEmpty([string]$v)) { $child.psbase.Properties[$n].Value = $v } }
                & $set 'displayName' (Get-MigString $Contact 'DisplayName')
                & $set 'givenName' (Get-MigString $Contact 'GivenName')
                & $set 'sn' (Get-MigString $Contact 'Surname')
                & $set 'description' (Get-MigString $Contact 'Description')
                & $set 'mail' (Get-MigString $Contact 'Mail')
                if ($proxies.Count) { $child.psbase.Properties['proxyAddresses'].Value = [object[]]$proxies }
                if ($script:Ad.ExtraProperties -contains 'targetAddress') {
                    & $set 'mailNickname' (Get-MigString $Contact 'MailNickname')
                    & $set 'targetAddress' (Get-MigString $Contact 'TargetAddress')
                    if ((Get-MigString $Contact 'HideFromAddressLists') -ieq 'TRUE') { $child.psbase.Properties['msExchHideFromAddressLists'].Value = $true }
                }
                $child.psbase.CommitChanges()
                $child.psbase.RefreshCache([string[]]@('objectGUID', 'distinguishedName'))
                $newGuid = (New-Object System.Guid -ArgumentList (, [byte[]]$child.psbase.Properties['objectGUID'][0])).ToString()
                $newDn = [string]$child.psbase.Properties['distinguishedName'][0]
            }
            finally { $child.Dispose() }
        }
        finally { $parent.Dispose() }
        foreach ($g in @(Get-MigProp $Contact 'Groups')) {
            if ($null -eq $g) { continue }
            $groupDn = Get-MigString $g 'DistinguishedName'
            try {
                $ge = New-MigDirectoryEntry -Path "LDAP://$($script:Ad.Server)/$groupDn"
                try { [void]$ge.psbase.Properties['member'].Add($newDn); $ge.psbase.CommitChanges() } finally { $ge.Dispose() }
            }
            catch { $failed.Add((Get-MigString $g 'Name')) }
        }
        return [pscustomobject]@{ ObjectGUID = $newGuid; GroupsFailed = $failed.ToArray() }
    }

    $external = Get-MigString $Contact 'ExternalEmailAddress'
    $new = New-MailContact -Name (Get-MigString $Contact 'Name') -DisplayName (Get-MigString $Contact 'DisplayName') -Alias (Get-MigString $Contact 'Alias') -ExternalEmailAddress $external -ErrorAction Stop
    $newGuid = [string]$new.Guid
    $smtpAndX500 = [string[]]@($proxies | Where-Object { $_ -imatch '^(smtp|x500):' })
    Set-MailContact -Identity $newGuid -EmailAddresses $smtpAndX500 -HiddenFromAddressListsEnabled ([bool](Get-MigProp $Contact 'HiddenFromAddressListsEnabled')) -Confirm:$false -ErrorAction Stop
    foreach ($g in @(Get-MigProp $Contact 'Groups')) {
        if ($null -eq $g) { continue }
        try { Add-DistributionGroupMember -Identity (Get-MigString $g 'ObjectGUID') -Member $newGuid -BypassSecurityGroupManagerCheck -Confirm:$false -ErrorAction Stop }
        catch { $failed.Add((Get-MigString $g 'Name')) }
    }
    return [pscustomobject]@{ ObjectGUID = $newGuid; GroupsFailed = $failed.ToArray() }
}

function Get-MigUpnSuffixes {
    param([ValidateSet('AD', 'EXO')][string]$Directory = 'AD')
    Assert-MigConnected -Directory $Directory

    if ($Directory -eq 'EXO') {
        foreach ($d in @($script:Cloud.AcceptedDomains)) { $d }
        return
    }

    if ($script:Fake) {
        foreach ($s in @($script:Fake.UpnSuffixes)) { $s }
        return
    }

    $partitions = "CN=Partitions,$($script:Ad.ConfigDN)"
    $entry = New-MigDirectoryEntry -Path "LDAP://$($script:Ad.Server)/$partitions"
    try {
        $entry.psbase.RefreshCache([string[]]@('uPNSuffixes'))
        foreach ($s in $entry.psbase.Properties['uPNSuffixes']) { [string]$s }
    }
    finally { $entry.Dispose() }

    $root = New-MigDirectoryEntry -Path "LDAP://$($script:Ad.Server)/$partitions"
    $searcher = New-Object System.DirectoryServices.DirectorySearcher($root)
    $searcher.Filter = '(&(objectClass=crossRef)(systemFlags:1.2.840.113556.1.4.803:=2))'
    $searcher.SearchScope = [System.DirectoryServices.SearchScope]::OneLevel
    [void]$searcher.PropertiesToLoad.Add('dnsRoot')
    $results = $null
    try {
        $results = $searcher.FindAll()
        foreach ($r in $results) { foreach ($d in $r.Properties['dnsroot']) { [string]$d } }
    }
    finally {
        if ($results) { $results.Dispose() }
        $searcher.Dispose()
        $root.Dispose()
    }
}

function Find-SmtpMigrationCandidates {
    <#
    .SYNOPSIS
        Lists every account to consider, so nobody has to build a CSV by hand.
    .DESCRIPTION
        -Change Smtp:    users and groups whose PRIMARY email address is on the old domain.
        -Change UpnOnly: users whose sign-in name (UPN) ends in the old domain.
        AD results can be limited to one OU (-SearchBase, including sub-OUs) and/or to the
        members of a group (-MemberOfGroup, nested membership included).
        For EXO only cloud-only objects are listed.
    #>
    [CmdletBinding()]
    param(
        [AllowEmptyString()][string]$OldDomain,
        [ValidateSet('AD', 'EXO')][string]$Directory = 'AD',
        [ValidateSet('Smtp', 'UpnOnly', 'RoutingAddress', 'TargetAddress', 'ClearTargetAddress')][string]$Change = 'Smtp',
        [string]$SearchBase,
        [string]$MemberOfGroup,
        [string]$RoutingDomain
    )
    Assert-MigConnected -Directory $Directory
    if (@('RoutingAddress', 'TargetAddress', 'ClearTargetAddress') -contains $Change) {
        foreach ($c in @(Find-MigRoutingCandidates -Change $Change -SearchBase $SearchBase -MemberOfGroup $MemberOfGroup -RoutingDomain $RoutingDomain)) { $c }
        return
    }
    $OldDomain = ConvertTo-SmtpMigrationDomain -Domain $OldDomain
    $SearchBase = $(if ($SearchBase) { $SearchBase.Trim() } else { '' })
    $MemberOfGroup = $(if ($MemberOfGroup) { $MemberOfGroup.Trim() } else { '' })
    if ($Directory -eq 'EXO' -and ($SearchBase -or $MemberOfGroup)) {
        throw 'OU and group limits apply to Active Directory only.'
    }

    if ($script:Fake) {
        $objects = @(Get-MigFakeObjects -Directory $Directory | Where-Object { $_.ObjectClass -eq 'user' -or $_.ObjectClass -eq 'group' })
        if ($SearchBase) { $objects = @($objects | Where-Object { (Get-MigString $_ 'DistinguishedName') -like "*,$SearchBase" }) }
        if ($MemberOfGroup) { throw 'Group limits are not available in demo mode.' }
    }
    elseif ($Directory -eq 'AD') {
        $v = Escape-MigLdapValue -Value $OldDomain
        if ($Change -eq 'UpnOnly') { $filter = "(&(objectCategory=person)(objectClass=user)(userPrincipalName=*@$v))" }
        else { $filter = Get-MigLdapFilter -Kind OldDomain -Value $OldDomain }

        if ($MemberOfGroup) {
            if ($MemberOfGroup -match '^(CN|OU)=.+,DC=') { $groupDN = $MemberOfGroup }
            else {
                $groups = @(Find-MigGroup -By Name -Value $MemberOfGroup)
                if ($groups.Count -eq 0) { $groups = @(Find-MigGroup -By SamAccountName -Value $MemberOfGroup) }
                if ($groups.Count -ne 1) { throw "Found $($groups.Count) groups called '$MemberOfGroup'. Type the group's exact name or its distinguished name." }
                $groupDN = $groups[0].DistinguishedName
            }
            $filter = "(&$filter(memberOf:1.2.840.113556.1.4.1941:=$(Escape-MigLdapValue -Value $groupDN)))"
        }

        $objects = @(Invoke-MigLdapSearch -Filter $filter -SearchBase $(if ($SearchBase) { $SearchBase } else { $null }))
    }
    elseif ($Change -eq 'UpnOnly') {
        $objects = @(Get-User -ResultSize Unlimited -ErrorAction Stop |
                Where-Object { -not $_.IsDirSynced -and ([string]$_.UserPrincipalName) -like "*@$OldDomain" } |
                ForEach-Object {
                    [pscustomobject]@{ Directory = 'EXO'; ObjectClass = 'user'; IsDirSynced = $false; UserPrincipalName = [string]$_.UserPrincipalName
                        sAMAccountName = ''; mail = [string]$_.WindowsEmailAddress; proxyAddresses = [string[]]@() }
                })
    }
    else {
        $objects = @(Get-EXORecipient -ResultSize Unlimited -Properties IsDirSynced -RecipientTypeDetails $script:CloudSupportedTypes -ErrorAction Stop |
                Where-Object { -not $_.IsDirSynced -and ([string]$_.PrimarySmtpAddress) -like "*@$OldDomain" } |
                ForEach-Object { ConvertFrom-MigCloudRecipient -Recipient $_ })
    }

    foreach ($o in $objects) {
        if ($Directory -eq 'EXO' -and [bool](Get-MigProp $o 'IsDirSynced')) { continue }

        if ($Change -eq 'UpnOnly') {
            if ((Get-MigString $o 'ObjectClass') -ne 'user') { continue }
            $upn = Split-MigAddress -Address (Get-MigString $o 'UserPrincipalName')
            if (-not $upn -or $upn.Domain -ine $OldDomain) { continue }
            if ($Directory -eq 'AD') { [pscustomobject]@{ Username = Get-MigString $o 'sAMAccountName' } }
            elseif (Get-MigString $o 'mail') { [pscustomobject]@{ EmailAddress = Get-MigString $o 'mail' } }
            continue
        }

        $primary = @(Get-MigPrimarySmtp -ProxyAddresses @(Get-MigProxyList -AdObject $o))
        if ($primary.Count -ne 1) { continue }
        $parts = Split-MigAddress -Address $primary[0].Substring(5)
        if ($parts -and $parts.Domain -ieq $OldDomain) {
            [pscustomobject]@{ EmailAddress = $primary[0].Substring(5) }
        }
    }
}

function Get-MigGroupDN {
    param([Parameter(Mandatory = $true)][string]$Group)
    if ($Group -match '^(CN|OU)=.+,DC=') { return $Group }
    $groups = @(Find-MigGroup -By Name -Value $Group)
    if ($groups.Count -eq 0) { $groups = @(Find-MigGroup -By SamAccountName -Value $Group) }
    if ($groups.Count -ne 1) { throw "Found $($groups.Count) groups called '$Group'. Type the group's exact name or its distinguished name." }
    return $groups[0].DistinguishedName
}

function Find-MigRoutingCandidates {
    <#
        AD only. Lists accounts for the hybrid routing changes:
          RoutingAddress     - mail-enabled users and groups that do not yet have an address @RoutingDomain
          ClearTargetAddress - users with an on-premises mailbox whose targetAddress points to *.onmicrosoft.com
        TargetAddress is deliberately not searchable: list those accounts yourself.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$Change,
        [string]$SearchBase,
        [string]$MemberOfGroup,
        [string]$RoutingDomain
    )
    if ($Change -eq 'TargetAddress') {
        throw 'For "point mail to Microsoft 365" list the accounts yourself (CSV or typed list). Pointing every account at Microsoft 365 at once is not offered on purpose.'
    }
    Assert-MigConnected -Directory AD
    $SearchBase = $(if ($SearchBase) { $SearchBase.Trim() } else { '' })
    $MemberOfGroup = $(if ($MemberOfGroup) { $MemberOfGroup.Trim() } else { '' })
    if ($Change -eq 'RoutingAddress') { $RoutingDomain = ConvertTo-SmtpMigrationDomain -Domain $RoutingDomain }

    if ($script:Fake) {
        if ($MemberOfGroup) { throw 'Group limits are not available in demo mode.' }
        $objects = @(Get-MigFakeObjects -Directory AD | Where-Object { $_.ObjectClass -eq 'user' -or $_.ObjectClass -eq 'group' })
        if ($SearchBase) { $objects = @($objects | Where-Object { (Get-MigString $_ 'DistinguishedName') -like "*,$SearchBase" }) }
    }
    else {
        if (-not ($script:Ad.ExtraProperties -contains 'targetAddress')) { throw 'This forest has no Exchange attributes (targetAddress), so there is no hybrid routing to change.' }
        if ($Change -eq 'RoutingAddress') { $filter = '(&(|(&(objectCategory=person)(objectClass=user))(objectClass=group))(proxyAddresses=SMTP:*))' }
        else { $filter = '(&(objectCategory=person)(objectClass=user)(homeMDB=*)(targetAddress=*onmicrosoft.com*))' }
        if ($MemberOfGroup) { $filter = "(&$filter(memberOf:1.2.840.113556.1.4.1941:=$(Escape-MigLdapValue -Value (Get-MigGroupDN -Group $MemberOfGroup))))" }
        $objects = @(Invoke-MigLdapSearch -Filter $filter -SearchBase $(if ($SearchBase) { $SearchBase } else { $null }))
    }

    foreach ($o in $objects) {
        $proxies = @(Get-MigProxyList -AdObject $o)
        $primary = @(Get-MigPrimarySmtp -ProxyAddresses $proxies)
        if ($primary.Count -ne 1) { continue }
        if ($Change -eq 'RoutingAddress') {
            if (@($proxies | Where-Object { $_ -imatch ('^smtp:[^@]+@' + [regex]::Escape($RoutingDomain) + '$') }).Count -gt 0) { continue }
        }
        else {
            if ((Get-MigString $o 'ObjectClass') -ne 'user' -or -not (Get-MigString $o 'HomeMDB')) { continue }
            if ((Get-MigString $o 'targetAddress') -notmatch 'onmicrosoft\.com') { continue }
        }
        [pscustomobject]@{ EmailAddress = $primary[0].Substring(5) }
    }
}
