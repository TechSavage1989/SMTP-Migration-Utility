# Domain discovery, OU and group pickers, and UPN suffix management.
# Dot-sourced by SmtpMigration.psm1. PowerShell 3.0 compatible.

# =============================================================================
# Organizational units and groups (for the pickers)
# =============================================================================

function Get-SmtpMigrationOrganizationalUnits {
    <#
    .SYNOPSIS
        Every OU (plus the built-in Users container) in the connected domain, for the OU picker. Read-only.
        Returns Name, DistinguishedName and ParentDN, sorted by path.
    #>
    [CmdletBinding()]
    param([int]$Max = 20000)
    Assert-MigConnected -Directory AD

    $rows = New-Object System.Collections.Generic.List[object]
    if ($script:Fake) {
        $seen = @{}
        $domainDN = 'DC=' + (($script:Ad.DomainName -split '\.') -join ',DC=')
        $dns = @($script:Fake.Objects | Where-Object { $_.Directory -ne 'EXO' } | ForEach-Object { [string]$_.DistinguishedName })
        if ($script:Fake.ContainsKey('Ous')) { $dns += @($script:Fake.Ous | Where-Object { $_ }) }
        foreach ($dn in $dns) {
            # Every OU above the object.
            $parts = @($dn -split '(?<!\\),')
            for ($i = 0; $i -lt $parts.Count; $i++) {
                if ($parts[$i] -match '^OU=') {
                    $ou = ($parts[$i..($parts.Count - 1)]) -join ','
                    if (-not $seen.ContainsKey($ou)) { $seen[$ou] = $true }
                }
            }
        }
        foreach ($ou in $seen.Keys) {
            $parts = @($ou -split '(?<!\\),', 2)
            $rows.Add([pscustomobject]@{ Name = ($parts[0] -replace '^OU=', ''); DistinguishedName = $ou; ParentDN = $(if ($parts.Count -gt 1) { $parts[1] } else { $domainDN }) })
        }
        $rows.Add([pscustomobject]@{ Name = 'Users'; DistinguishedName = "CN=Users,$domainDN"; ParentDN = $domainDN })
        return @($rows | Sort-Object { Get-MigOuSortKey $_.DistinguishedName })
    }

    $root = New-MigDirectoryEntry -Path "LDAP://$($script:Ad.Server)/$($script:Ad.DomainDN)"
    $searcher = New-Object System.DirectoryServices.DirectorySearcher($root)
    $searcher.Filter = '(|(objectClass=organizationalUnit)(&(objectClass=container)(|(cn=Users)(cn=Computers))))'
    $searcher.SearchScope = [System.DirectoryServices.SearchScope]::Subtree
    $searcher.PageSize = 500
    $searcher.SizeLimit = $Max
    foreach ($p in @('name', 'distinguishedName')) { [void]$searcher.PropertiesToLoad.Add($p) }
    $results = $null
    try {
        $results = $searcher.FindAll()
        foreach ($r in $results) {
            $dn = [string]@($r.Properties['distinguishedname'])[0]
            if (-not $dn) { continue }
            $parts = @($dn -split '(?<!\\),', 2)
            $rows.Add([pscustomobject]@{ Name = [string]@($r.Properties['name'])[0]; DistinguishedName = $dn; ParentDN = $(if ($parts.Count -gt 1) { $parts[1] } else { '' }) })
        }
    }
    finally {
        if ($results) { $results.Dispose() }
        $searcher.Dispose()
        $root.Dispose()
    }
    return @($rows | Sort-Object { Get-MigOuSortKey $_.DistinguishedName })
}

function Get-MigOuSortKey {
    # "OU=B,OU=A,DC=x" sorts as "a/b" so children follow their parent.
    param([string]$DistinguishedName)
    $names = @($DistinguishedName -split '(?<!\\),' | Where-Object { $_ -notmatch '^DC=' } | ForEach-Object { ($_ -replace '^(OU|CN)=', '').ToLowerInvariant() })
    [array]::Reverse($names)
    return ($names -join '/')
}

function Find-SmtpMigrationGroups {
    <#
    .SYNOPSIS
        Groups whose name, logon name or email address contains the text (blank = all, up to -Max). Read-only.
    #>
    [CmdletBinding()]
    param([string]$Text, [int]$Max = 500)
    Assert-MigConnected -Directory AD
    $Text = [string]$Text
    $Text = $Text.Trim()

    if ($script:Fake) {
        $found = @(Get-MigFakeObjects -Directory AD | Where-Object {
                $_.ObjectClass -eq 'group' -and (-not $Text -or (Get-MigString $_ 'Name') -like "*$Text*" -or (Get-MigString $_ 'sAMAccountName') -like "*$Text*" -or (Get-MigString $_ 'mail') -like "*$Text*")
            })
        return @($found | Select-Object -First $Max | ForEach-Object {
                [pscustomobject]@{ Name = $_.Name; SamAccountName = $_.sAMAccountName; Mail = $_.mail; DistinguishedName = $_.DistinguishedName }
            } | Sort-Object Name)
    }

    $filter = '(objectClass=group)'
    if ($Text) {
        $v = Escape-MigLdapValue -Value $Text
        $filter = "(&(objectClass=group)(|(name=*$v*)(sAMAccountName=*$v*)(mail=*$v*)))"
    }
    $rows = @(Invoke-MigLdapSearch -Filter $filter -SizeLimit $Max)
    return @($rows | ForEach-Object { [pscustomobject]@{ Name = $_.Name; SamAccountName = $_.sAMAccountName; Mail = $_.mail; DistinguishedName = $_.DistinguishedName } } | Sort-Object Name)
}

# =============================================================================
# Domain discovery
# =============================================================================

function Get-SmtpMigrationDomainInfo {
    <#
    .SYNOPSIS
        What the connected environment already uses: the AD domain, its sign-in (UPN) suffixes,
        the email domains on accounts (with counts), and Exchange accepted domains when connected.
        Read-only. Used to suggest the old domain and to spot a new domain that is not a UPN suffix yet.
    #>
    [CmdletBinding()]
    param([int]$MaxAccounts = 50000)
    Assert-MigConnected -Directory AD

    $suffixes = @(Get-MigUpnSuffixes -Directory AD | Where-Object { $_ } | ForEach-Object { ([string]$_).ToLowerInvariant() } | Select-Object -Unique)
    $counts = @{}
    if ($script:Fake) {
        foreach ($o in @(Get-MigFakeObjects -Directory AD)) {
            $m = Get-MigString $o 'mail'
            if ($m -and $m.Contains('@')) { $d = $m.Split('@')[1].ToLowerInvariant(); $counts[$d] = 1 + $(if ($counts.ContainsKey($d)) { $counts[$d] } else { 0 }) }
        }
    }
    else {
        $root = New-MigDirectoryEntry -Path "LDAP://$($script:Ad.Server)/$($script:Ad.DomainDN)"
        $searcher = New-Object System.DirectoryServices.DirectorySearcher($root)
        $searcher.Filter = '(&(mail=*)(|(&(objectCategory=person)(objectClass=user))(objectClass=group)(objectClass=contact)))'
        $searcher.SearchScope = [System.DirectoryServices.SearchScope]::Subtree
        $searcher.PageSize = 1000
        $searcher.SizeLimit = $MaxAccounts
        [void]$searcher.PropertiesToLoad.Add('mail')
        $results = $null
        try {
            $results = $searcher.FindAll()
            foreach ($r in $results) {
                $m = [string]@($r.Properties['mail'])[0]
                if ($m -and $m.Contains('@')) { $d = $m.Split('@')[1].ToLowerInvariant(); $counts[$d] = 1 + $(if ($counts.ContainsKey($d)) { $counts[$d] } else { 0 }) }
            }
        }
        finally {
            if ($results) { $results.Dispose() }
            $searcher.Dispose()
            $root.Dispose()
        }
    }
    $mailDomains = @($counts.Keys | ForEach-Object { [pscustomobject]@{ Domain = $_; Accounts = $counts[$_] } } | Sort-Object @{ Expression = 'Accounts'; Descending = $true }, Domain)

    $accepted = New-Object System.Collections.Generic.List[string]
    if ($script:Cloud.Connected) { foreach ($d in @($script:Cloud.AcceptedDomains)) { if ($d) { $accepted.Add(([string]$d).ToLowerInvariant()) } } }
    try {
        if ((Get-SmtpMigrationExchangeServerConnection).Connected) {
            foreach ($d in @(Invoke-MigExCmd -Source OnPrem -Name 'Get-AcceptedDomain' -Parameters @{})) {
                $n = [string](Get-MigString $d 'DomainName')
                if ($n -and -not ($accepted -contains $n.ToLowerInvariant())) { $accepted.Add($n.ToLowerInvariant()) }
            }
        }
    }
    catch { }

    $suggested = ''
    $public = @($mailDomains | Where-Object { $_.Domain -notlike '*.onmicrosoft.com' -and $_.Domain -notlike '*.local' })
    if ($public.Count -gt 0) { $suggested = $public[0].Domain }

    return [pscustomobject]@{
        Mode               = $script:Ad.Mode
        DomainName         = $script:Ad.DomainName
        UpnSuffixes        = [string[]]$suffixes
        MailDomains        = $mailDomains
        AcceptedDomains    = [string[]]@($accepted | Select-Object -Unique)
        SuggestedOldDomain = $suggested
        CanAddUpnSuffix    = (Test-SmtpMigrationUpnSuffixWritable)
    }
}

# =============================================================================
# UPN suffixes (forest-wide; needs Enterprise Admins or delegated rights)
# =============================================================================

function Test-SmtpMigrationUpnSuffixWritable {
    <#
    .SYNOPSIS
        $true when the signed-in account may change the forest's UPN suffixes. Read-only:
        asks AD which attributes of CN=Partitions this account may write.
    #>
    Assert-MigConnected -Directory AD
    if ($script:Fake) { return $true }
    $entry = New-MigDirectoryEntry -Path "LDAP://$($script:Ad.Server)/CN=Partitions,$($script:Ad.ConfigDN)"
    try {
        $entry.psbase.RefreshCache([string[]]@('allowedAttributesEffective'))
        foreach ($a in $entry.psbase.Properties['allowedAttributesEffective']) { if ([string]$a -ieq 'uPNSuffixes') { return $true } }
        return $false
    }
    catch { return $false }
    finally { $entry.Dispose() }
}

function Test-MigUpnSuffixText {
    param([string]$Suffix)
    return [bool]($Suffix -match '^(?=.{3,253}$)([a-z0-9]([a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z]{2,63}$')
}

function Set-MigUpnSuffix {
    # Adds or removes one forest UPN suffix and reads it back.
    param([Parameter(Mandatory = $true)][string]$Suffix, [Parameter(Mandatory = $true)][ValidateSet('Add', 'Remove')][string]$Action)
    if ($script:Fake) {
        $list = @($script:Fake.UpnSuffixes | Where-Object { $_ -ine $Suffix })
        if ($Action -eq 'Add') { $list += $Suffix }
        $script:Fake.UpnSuffixes = $list
        $script:Fake.WriteCount++
    }
    else {
        $entry = New-MigDirectoryEntry -Path "LDAP://$($script:Ad.Server)/CN=Partitions,$($script:Ad.ConfigDN)"
        try {
            $entry.psbase.RefreshCache([string[]]@('uPNSuffixes'))
            $values = $entry.psbase.Properties['uPNSuffixes']
            if ($Action -eq 'Add') { [void]$values.Add($Suffix) } else { $values.Remove($Suffix) }
            $entry.psbase.CommitChanges()
        }
        catch [System.UnauthorizedAccessException] { throw 'Access denied. Adding or removing a sign-in (UPN) suffix needs Enterprise Admins rights (or rights delegated on CN=Partitions in the configuration partition).' }
        catch {
            if ($_.Exception.Message -match 'access|denied|insufficient') { throw 'Access denied. Adding or removing a sign-in (UPN) suffix needs Enterprise Admins rights (or rights delegated on CN=Partitions in the configuration partition).' }
            throw
        }
        finally { $entry.Dispose() }
    }
    $now = @(Get-MigUpnSuffixes -Directory AD | ForEach-Object { ([string]$_).ToLowerInvariant() })
    $present = $now -contains $Suffix.ToLowerInvariant()
    if ($Action -eq 'Add' -and -not $present) { throw "Verification failed: '$Suffix' is not listed after adding it. Replication to this domain controller may be slow; check again in a minute." }
    if ($Action -eq 'Remove' -and $present) { throw "Verification failed: '$Suffix' is still listed after removing it." }
}

function Add-SmtpMigrationUpnSuffix {
    <#
    .SYNOPSIS
        Adds a sign-in (UPN) suffix to the forest so accounts can sign in as name@Suffix.
        Saves PreChange-Backup.json first, so "Undo a run" can remove it again.
    .PARAMETER Confirmation
        Must be exactly ADD.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Suffix,
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Confirmation,
        [Parameter(Mandatory = $true)][string]$OutputRoot
    )
    if ($Confirmation -cne 'ADD') { throw 'Confirmation must be exactly ADD (uppercase). No changes were made.' }
    Assert-MigConnected -Directory AD
    $Suffix = $Suffix.Trim().ToLowerInvariant()
    if (-not (Test-MigUpnSuffixText $Suffix)) { throw "'$Suffix' is not a valid domain name." }
    $existing = @(Get-MigUpnSuffixes -Directory AD | ForEach-Object { ([string]$_).ToLowerInvariant() })
    if ($existing -contains $Suffix) { throw "'$Suffix' is already a sign-in suffix. Nothing to do." }
    if (-not (Test-SmtpMigrationUpnSuffixWritable)) {
        throw 'This account cannot change the forest''s sign-in (UPN) suffixes. Sign in as a member of Enterprise Admins (tick "Use other credentials" on the Connect page), or ask someone who is to add it in "Active Directory Domains and Trusts".'
    }

    $folder = New-SmtpMigrationOutputFolder -Root $OutputRoot -Label 'UpnSuffix'
    $backup = Join-Path $folder 'PreChange-Backup.json'
    [pscustomobject]@{
        FormatVersion = 3
        Tool          = 'SmtpMigration'
        Kind          = 'UpnSuffix'
        Settings      = [pscustomobject]@{ Server = $script:Ad.Server; Domain = $script:Ad.DomainName; CreatedUtc = (Get-Date).ToUniversalTime().ToString('o'); SuffixesBefore = $existing }
        Objects       = @([pscustomobject]@{ Directory = 'AD'; ObjectType = 'UpnSuffix'; Name = $Suffix; SamAccountName = $Suffix; ObjectGUID = $Suffix; Added = $Suffix })
    } | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $backup -Encoding UTF8

    Set-MigUpnSuffix -Suffix $Suffix -Action Add
    return [pscustomobject]@{ Suffix = $Suffix; Folder = $folder; BackupJson = $backup }
}

function Get-MigUpnSuffixRollbackPlan {
    param([Parameter(Mandatory = $true)]$Document)
    Assert-MigConnected -Directory AD
    $now = @(Get-MigUpnSuffixes -Directory AD | ForEach-Object { ([string]$_).ToLowerInvariant() })
    foreach ($entry in @($Document.Objects | Where-Object { $null -ne $_ })) {
        $suffix = ([string]$entry.Added).ToLowerInvariant()
        $row = [ordered]@{
            Directory = 'AD'; ObjectType = 'UpnSuffix'; Name = $suffix; SamAccountName = $suffix; Status = ''
            CurrentPrimarySMTP = ''; RestorePrimarySMTP = ''; AddressesToRemove = "UPN suffix $suffix"; AddressesToRestore = ''
            Kind = 'UpnSuffix'; Note = ''; ObjectGUID = $suffix
        }
        if (-not ($now -contains $suffix)) { $row.Status = 'UNCHANGED'; $row.Note = 'The suffix is already gone.' }
        else {
            $users = @(Get-MigUpnSuffixUsers -Suffix $suffix -Max 5)
            if ($users.Count -gt 0) { $row.Status = 'BLOCKED'; $row.Note = "Still used by $($users.Count)$(if ($users.Count -ge 5) { '+' }) account(s), e.g. $($users[0]). Undo their sign-in change first." }
            else { $row.Status = 'RESTORE'; $row.Note = 'Removes the sign-in suffix this tool added. No account uses it.' }
        }
        [pscustomobject]$row
    }
}

function Get-MigUpnSuffixUsers {
    param([string]$Suffix, [int]$Max = 5)
    if ($script:Fake) {
        return @(Get-MigFakeObjects -Directory AD | Where-Object { (Get-MigString $_ 'UserPrincipalName') -like "*@$Suffix" } | Select-Object -First $Max | ForEach-Object { $_.UserPrincipalName })
    }
    $v = Escape-MigLdapValue -Value $Suffix
    return @(Invoke-MigLdapSearch -Filter "(userPrincipalName=*@$v)" -SizeLimit $Max | ForEach-Object { $_.UserPrincipalName })
}

function Invoke-MigUpnSuffixRollbackItem {
    param([Parameter(Mandatory = $true)]$Item)
    $suffix = [string]$Item.Name
    if (@(Get-MigUpnSuffixUsers -Suffix $suffix -Max 1).Count -gt 0) { throw "'$suffix' is in use by at least one account, so it was not removed." }
    Set-MigUpnSuffix -Suffix $suffix -Action Remove
}
