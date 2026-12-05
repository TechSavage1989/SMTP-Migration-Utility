# =============================================================================
# Fixes from "How to fix" (1.2.0). Three ways to clear a skipped row without editing the CSV:
#
#   1. A different address for the row: Test-SmtpMigrationNewAddress (read-only) checks it, and
#      Add-SmtpMigrationAddressChoices (pure) puts it in the row's NewEmailAddress before the
#      check. The account itself is only changed by the normal, confirmed apply.
#   2. Remove the clashing address from the other object (Kind 'FixRemoveAddress').
#   3. Delete a duplicate contact that holds the address (Kind 'FixDeleteContact').
#
# 2 and 3 are directory writes and follow the app's full path: preview (Get-SmtpMigrationOwnerFixPlan,
# changes nothing) -> backup (PreChange-Backup.json) -> confirmation word (APPLY to remove an
# address, DELETE to delete a contact) -> re-check of the object just before the write -> verify
# after -> undo from the backup through Get-SmtpMigrationRollbackPlan / Invoke-SmtpMigrationRollback.
#
# Windows PowerShell 3.0 compatible.
# =============================================================================

$script:FixKinds = @('FixRemoveAddress', 'FixDeleteContact')

function Get-MigFixAddressPattern {
    return '^[A-Za-z0-9!#$%&''*+/=?^_`{|}~.-]+@(?:[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?\.)+[A-Za-z]{2,}$'
}

function Test-SmtpMigrationNewAddress {
    <#
    .SYNOPSIS
        Checks an address someone wants to give a row instead of the one the check worked out.
        Read-only: looks at the address, the accepted domains and every object that may hold it.
    .PARAMETER Plan
        The rows of the current check. An address another READY row will get counts as taken.
    .OUTPUTS
        Address, Ok, Reason, Owners (string[]).
    #>
    param(
        [Parameter(Mandatory = $true)]$Row,
        [AllowEmptyString()][string]$Address,
        [AllowEmptyCollection()][object[]]$Plan = @()
    )
    $a = ([string]$Address).Trim()
    $result = { param($ok, $reason, $owners) [pscustomobject]@{ Address = $a; Ok = [bool]$ok; Reason = [string]$reason; Owners = [string[]]@($owners) } }
    if (-not $a) { return (& $result $false 'Type the address this account should get.' @()) }
    if ($a.Contains(':') -or $a -match '\s' -or $a -notmatch (Get-MigFixAddressPattern) -or $a.StartsWith('.') -or $a.Contains('..') -or ($a -split '@')[0].EndsWith('.')) {
        return (& $result $false "'$a' is not a valid email address." @())
    }
    $domain = ($a -split '@')[-1].ToLowerInvariant()
    if ($script:Cloud.Connected -and -not (@($script:Cloud.AcceptedDomains) -icontains $domain)) {
        return (& $result $false "@$domain is not an accepted domain of your Microsoft 365 tenant." @())
    }
    $current = Get-MigString $Row 'CurrentPrimarySMTP'
    if ($current -and $current -ieq $a) { return (& $result $false 'That is already the main address of this account.' @()) }

    $guid = Get-MigString $Row 'ObjectGUID'
    $directory = Get-MigString $Row 'Directory'
    if (-not $directory) { $directory = 'AD' }
    $owners = New-Object System.Collections.Generic.List[string]
    if ($guid) { foreach ($c in @(Get-MigConflicts -Addresses @($a) -ExcludeObjectGUID $guid -Directory $directory)) { $owners.Add([string]$c) } }
    else {
        foreach ($o in @(Find-MigAddressOwner -Address $a -Directory $directory)) {
            $owners.Add("$a is already used by $(Get-MigString $o 'ObjectClass') '$(Get-MigString $o 'Name')' ($(Get-MigString $o 'DistinguishedName'))")
        }
    }
    $me = Get-MigString $Row 'InputIdentifier'
    foreach ($p in @($Plan)) {
        if ($null -eq $p -or (Get-MigString $p 'Status') -ne 'READY') { continue }
        if ($me -and (Get-MigString $p 'InputIdentifier') -eq $me) { continue }
        if ($guid -and (Get-MigString $p 'ObjectGUID') -eq $guid) { continue }
        $wanted = @((Get-MigString $p 'ProposedPrimarySMTP'), (Get-MigString $p 'ProposedUPN')) + @((Get-MigString $p 'NewAliases') -split '[;,]\s*')
        if (@($wanted | Where-Object { $_ -and $_.Trim() -ieq $a }).Count) { $owners.Add("$a is also given to '$(Get-MigString $p 'InputIdentifier')' in this list") }
    }
    if ($owners.Count) { return (& $result $false 'That address is already taken.' $owners.ToArray()) }
    return (& $result $true "$a is free. Nothing was changed." @())
}

function Add-SmtpMigrationAddressChoices {
    <#
    .SYNOPSIS
        Puts addresses chosen in the app (How to fix > Use a different address) into the rows of a
        list before the check, as their NewEmailAddress. Pure: returns copies, changes nothing else.
    .PARAMETER Choices
        Hashtable of identifier (as the list has it, any case) -> address.
    #>
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Targets,
        [hashtable]$Choices
    )
    $map = @{}
    if ($Choices) { foreach ($k in @($Choices.Keys)) { $v = ([string]$Choices[$k]).Trim(); if ($k -and $v) { $map[([string]$k).Trim().ToLowerInvariant()] = $v } } }
    foreach ($t in @($Targets)) {
        if ($null -eq $t) { continue }
        $id = (Get-MigRowIdentifier -Row $t).ToLowerInvariant()
        if (-not $map.ContainsKey($id)) { $t; continue }
        $copy = [ordered]@{}
        foreach ($p in $t.PSObject.Properties) { $copy[$p.Name] = $p.Value }
        foreach ($c in $script:NewAddressColumns) { if ($copy.Contains($c)) { $copy[$c] = '' } }
        $copy['NewEmailAddress'] = $map[$id]
        $copy['AddressChosenInApp'] = 'Yes'
        [pscustomobject]$copy
    }
}

function ConvertFrom-MigAddressChoiceText {
    param([string]$Text)
    if (-not $Text -or -not $Text.Trim()) { return }
    # Assigned first: Windows PowerShell passes a JSON array down the pipeline as one object.
    try { $parsed = ConvertFrom-Json -InputObject $Text } catch { return }
    foreach ($i in @($parsed)) {
        if ($null -eq $i) { continue }
        $id = Get-MigString $i 'Id'; $address = Get-MigString $i 'Address'
        if (-not $id -or -not $address) { continue }
        [pscustomobject]@{ Id = $id; Address = $address; OldDomain = Get-MigString $i 'OldDomain'; NewDomain = Get-MigString $i 'NewDomain'; Directory = Get-MigString $i 'Directory'; Chosen = Get-MigString $i 'Chosen' }
    }
}

function Set-SmtpMigrationAddressChoice {
    <#
    .SYNOPSIS
        Adds, replaces or removes one address chosen in How to fix. Pure: takes the saved text (the
        AddressChoices setting) and returns the new text. A choice belongs to one list entry, one
        pair of domains and one directory, so it never changes a different migration.
    #>
    param(
        [AllowEmptyString()][string]$Text,
        [Parameter(Mandatory = $true)][string]$Identifier,
        [string]$Address,
        [AllowEmptyString()][string]$OldDomain,
        [AllowEmptyString()][string]$NewDomain,
        [string]$Directory = 'AD',
        [switch]$Remove
    )
    $id = $Identifier.Trim()
    $keep = New-Object System.Collections.Generic.List[object]
    foreach ($c in @(ConvertFrom-MigAddressChoiceText -Text $Text)) {
        $same = ($c.Id -ieq $id) -and ($c.OldDomain -ieq $OldDomain) -and ($c.NewDomain -ieq $NewDomain) -and ($c.Directory -ieq $Directory)
        if (-not $same) { $keep.Add($c) }
    }
    if (-not $Remove) {
        if (-not $Address -or -not $Address.Trim()) { throw 'Type the address to use.' }
        $keep.Add([pscustomobject]@{ Id = $id; Address = $Address.Trim(); OldDomain = [string]$OldDomain; NewDomain = [string]$NewDomain; Directory = $Directory; Chosen = (Get-Date).ToString('yyyy-MM-dd') })
    }
    if ($keep.Count -eq 0) { return '' }
    return (ConvertTo-Json -InputObject $keep.ToArray() -Depth 3 -Compress)
}

function Get-SmtpMigrationAddressChoiceMap {
    # The chosen addresses that belong to this check (same domains and directory), as identifier -> address. Pure.
    param([AllowEmptyString()][string]$Text, [AllowEmptyString()][string]$OldDomain, [AllowEmptyString()][string]$NewDomain, [string]$Directory = 'AD')
    $map = @{}
    foreach ($c in @(ConvertFrom-MigAddressChoiceText -Text $Text)) {
        if ($c.OldDomain -ieq $OldDomain -and $c.NewDomain -ieq $NewDomain -and $c.Directory -ieq $Directory) { $map[$c.Id.ToLowerInvariant()] = $c.Address }
    }
    return $map
}

# -----------------------------------------------------------------------------
# Preview of a fix on the object that holds the address
# -----------------------------------------------------------------------------

function Get-MigObjectTypeName {
    param($Object)
    $class = Get-MigString $Object 'ObjectClass'
    switch ($class) { 'group' { 'Group' } 'contact' { 'Contact' } 'user' { 'User' } default { $(if ($class) { (Get-Culture).TextInfo.ToTitleCase($class) } else { 'Object' }) } }
}

function Get-SmtpMigrationOwnerFixPlan {
    <#
    .SYNOPSIS
        Preview of one fix on the object that already holds the address a row wants. Changes nothing.
    .PARAMETER Action
        RemoveAddress: take the address off that object (it must be one of its other addresses,
        not its main address or sign-in name). DeleteContact: delete that object (contacts only).
    .OUTPUTS
        Status (READY or BLOCKED), Action, Directory, ObjectType, Name, ObjectGUID, Address, Holds,
        ProxyAddresses (now), AfterProxyAddresses, Mail, Groups, Reason, ForRow.
    #>
    param(
        [Parameter(Mandatory = $true)]$Row,
        [Parameter(Mandatory = $true)][string]$ObjectGUID,
        [ValidateSet('AD', 'EXO')][string]$Directory = 'AD',
        [Parameter(Mandatory = $true)][string]$Address,
        [Parameter(Mandatory = $true)][ValidateSet('RemoveAddress', 'DeleteContact')][string]$Action
    )
    $address = $Address.Trim()
    $obj = Get-MigObject -ObjectGUID $ObjectGUID -Directory $Directory
    $proxies = [string[]]@(Get-MigProxyList -AdObject $obj)
    $mail = Get-MigString $obj 'mail'
    $upn = Get-MigString $obj 'UserPrincipalName'
    $class = Get-MigString $obj 'ObjectClass'
    $primary = @(Get-MigPrimarySmtp -ProxyAddresses $proxies | ForEach-Object { $_.Substring(5) })
    $holds = @()
    if ($primary -icontains $address) { $holds += 'Main address' }
    elseif (@($proxies | Where-Object { $_ -ieq "smtp:$address" }).Count) { $holds += 'Other address' }
    if ($mail -ieq $address -and -not ($primary -icontains $address)) { $holds += 'Mail value' }
    if ($upn -ieq $address) { $holds += 'Sign-in name' }

    $after = [string[]]@($proxies | Where-Object { -not ($_ -cmatch '^smtp:' -and $_.Substring(5) -ieq $address) })
    $row = [ordered]@{
        Status              = 'READY'
        Action              = $Action
        Directory           = $Directory
        ObjectType          = Get-MigObjectTypeName $obj
        Name                = Get-MigString $obj 'Name'
        SamAccountName      = Get-MigString $obj 'sAMAccountName'
        DistinguishedName   = Get-MigString $obj 'DistinguishedName'
        ObjectGUID          = Get-MigString $obj 'ObjectGUID'
        RecipientTypeDetails = Get-MigString $obj 'RecipientTypeDetails'
        Address             = $address
        Holds               = ($holds -join ', ')
        Mail                = $mail
        UserPrincipalName   = $upn
        ProxyAddresses      = $proxies
        AfterProxyAddresses = $(if ($Action -eq 'RemoveAddress') { $after } else { [string[]]@() })
        Groups              = [string[]]@()
        Reason              = ''
        ForRow              = $(if (Get-MigString $Row 'Name') { Get-MigString $Row 'Name' } else { Get-MigString $Row 'InputIdentifier' })
        ForRowGUID          = Get-MigString $Row 'ObjectGUID'
    }
    $block = { param($why) $row.Status = 'BLOCKED'; $row.Reason = $why }

    if ($row.ForRowGUID -and $row.ForRowGUID -eq $row.ObjectGUID) { & $block 'This is the account in the row itself, not the object that holds its address.' }
    elseif ($Directory -eq 'EXO' -and [bool](Get-MigProp $obj 'IsDirSynced')) { & $block 'This object is synced from on-premises Active Directory. Change it there: use the Active Directory object instead.' }
    elseif ($holds.Count -eq 0) { & $block "It no longer has $address. Run the check again." }
    elseif ($Action -eq 'RemoveAddress') {
        if ($holds -contains 'Main address' -or $holds -contains 'Mail value') { & $block "$address is the main address of this $($row.ObjectType.ToLowerInvariant()). Removing it would leave it without one. Delete it if it is a duplicate contact, or change its main address by hand first." }
        elseif ($holds -contains 'Sign-in name') { & $block "$address is the sign-in name of this account. The app does not change another account's sign-in name; change it by hand if it is wrong." }
        elseif ($Directory -eq 'EXO') {
            try { Get-MigCloudSetCommand -RecipientTypeDetails $row.RecipientTypeDetails | Out-Null }
            catch { & $block "A $($row.RecipientTypeDetails) cannot be changed from the app. Change it in the Exchange admin center." }
        }
        if ($row.Status -eq 'READY') { $row.Reason = "$address is removed from this $($row.ObjectType.ToLowerInvariant()). Its other addresses stay as they are." }
    }
    else {
        if ($class -ne 'contact') { & $block "Only a contact can be deleted from the app. This is a $($row.ObjectType.ToLowerInvariant()); remove the address from it instead, or deal with it by hand." }
        else {
            try { $row.Groups = [string[]]@(Get-MigContactGroups -ObjectGUID $row.ObjectGUID -Directory $Directory -DistinguishedName $row.DistinguishedName | ForEach-Object { [string]$_.Name }) } catch { }
            $row.Reason = 'The contact is deleted. Its name, addresses and groups are saved first, so Undo can make it again (as a new object).'
        }
    }
    [pscustomobject]$row
}

# -----------------------------------------------------------------------------
# Apply a fix: backup, word, re-check, write, verify
# -----------------------------------------------------------------------------

function Invoke-SmtpMigrationOwnerFix {
    <#
    .SYNOPSIS
        Applies READY rows of Get-SmtpMigrationOwnerFixPlan. All rows must be the same Action.
        RemoveAddress needs -Confirmation 'APPLY'; DeleteContact needs 'DELETE'. Saves
        PreChange-Backup.json first, re-reads each object just before writing (it must still be as
        the preview saw it) and reads it again afterwards.
    .OUTPUTS
        @{ Paths; Results }
    #>
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Plan,
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Confirmation,
        [string]$OutputRoot,
        [scriptblock]$OnProgress
    )
    $ready = @($Plan | Where-Object { $null -ne $_ -and $_.Status -eq 'READY' })
    if ($ready.Count -eq 0) { throw 'Nothing is ready to change.' }
    $actions = @($ready | ForEach-Object { [string]$_.Action } | Select-Object -Unique)
    if ($actions.Count -ne 1) { throw 'Remove addresses and delete contacts in separate steps.' }
    $action = $actions[0]
    $word = $(if ($action -eq 'DeleteContact') { 'DELETE' } else { 'APPLY' })
    if ($Confirmation -cne $word) { throw "Confirmation must be exactly $word (uppercase). No changes were made." }
    foreach ($d in @($ready | ForEach-Object { [string]$_.Directory } | Select-Object -Unique)) { Assert-MigConnected -Directory $d }

    $kind = $(if ($action -eq 'DeleteContact') { 'FixDeleteContact' } else { 'FixRemoveAddress' })
    $folder = New-SmtpMigrationOutputFolder -Root $OutputRoot -Label $(if ($action -eq 'DeleteContact') { 'Fix-DeleteContact' } else { 'Fix-RemoveAddress' })
    $paths = [pscustomobject]@{
        Folder     = $folder
        BackupJson = Join-Path $folder 'PreChange-Backup.json'
        PlanCsv    = Join-Path $folder 'Preflight-Plan.csv'
        ResultsCsv = Join-Path $folder 'PostChange-Results.csv'
    }

    # The backup: everything needed to put each object back, read again now.
    $objects = New-Object System.Collections.Generic.List[object]
    foreach ($item in $ready) {
        $entry = [ordered]@{
            Directory = [string]$item.Directory; ObjectType = [string]$item.ObjectType; Name = [string]$item.Name; SamAccountName = [string]$item.SamAccountName
            DistinguishedName = [string]$item.DistinguishedName; ObjectGUID = [string]$item.ObjectGUID; RecipientTypeDetails = [string]$item.RecipientTypeDetails
            Address = [string]$item.Address; Mail = [string]$item.Mail; UserPrincipalName = [string]$item.UserPrincipalName
            ProxyAddresses = [string[]]@($item.ProxyAddresses); ForRow = [string]$item.ForRow
        }
        if ($action -eq 'DeleteContact') { $entry['Contact'] = Get-MigContactSnapshot -ObjectGUID ([string]$item.ObjectGUID) -Directory ([string]$item.Directory) }
        $objects.Add([pscustomobject]$entry)
    }
    $document = [pscustomobject]@{
        FormatVersion = 3
        Tool          = 'SmtpMigration'
        Kind          = $kind
        Settings      = [pscustomobject]@{
            Action = $action; CreatedUtc = (Get-Date).ToUniversalTime().ToString('o')
            Mode = Get-MigDirectoryMode -Directory ([string]$ready[0].Directory); Server = Get-MigDirectoryServer -Directory ([string]$ready[0].Directory)
        }
        Objects       = $objects.ToArray()
    }
    $document | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $paths.BackupJson -Encoding UTF8
    Write-MigCsv -Rows @($Plan | ForEach-Object { New-MigFixCsvRow $_ }) -Path $paths.PlanCsv

    $results = New-Object System.Collections.Generic.List[object]
    $i = 0
    foreach ($item in $ready) {
        $i++
        Invoke-MigProgress -Callback $OnProgress -Index $i -Total $ready.Count -Text "$(if ($action -eq 'DeleteContact') { 'Deleting' } else { 'Changing' }) $($item.Name)"
        $guid = [string]$item.ObjectGUID; $directory = [string]$item.Directory
        $written = $false
        try {
            # Re-check just before the write: the object must still be as the preview saw it.
            $now = Get-MigObject -ObjectGUID $guid -Directory $directory
            $nowProxies = [string[]]@(Get-MigProxyList -AdObject $now)
            $wasProxies = [string[]]@($item.ProxyAddresses)
            if ((Compare-MigFixList $nowProxies $wasProxies) -or (Get-MigString $now 'mail') -cne [string]$item.Mail) {
                throw 'The object changed after the preview. Nothing was written. Look at it again.'
            }
            if ($action -eq 'RemoveAddress') {
                $target = [string[]]@($item.AfterProxyAddresses)
                if ($target.Count -ne $wasProxies.Count - 1) { throw "The address to remove was not found exactly once. Nothing was written." }
                $written = $true
                Set-MigProxyAndMail -ObjectGUID $guid -Directory $directory -ProxyAddresses $target -Mail ([string]$item.Mail)
                $verify = Get-MigObject -ObjectGUID $guid -Directory $directory
                $after = [string[]]@(Get-MigProxyList -AdObject $verify)
                if ($directory -eq 'EXO') { $after = [string[]]@($after | Where-Object { $_ -imatch '^smtp:' }); $target = [string[]]@($target | Where-Object { $_ -imatch '^smtp:' }) }
                if (@($after | Where-Object { $_ -imatch '^smtp:' -and $_.Substring(5) -ieq [string]$item.Address }).Count) { throw "Verification failed: $($item.Address) is still on it." }
                if (Compare-MigFixList $after $target) { throw 'Verification failed: its other addresses are not as they were.' }
                $results.Add((New-MigFixResult $item 'SUCCESS' 'No' '' "Removed $($item.Address)."))
            }
            else {
                if ((Get-MigString $now 'ObjectClass') -ne 'contact') { throw 'It is not a contact any more. Nothing was deleted.' }
                $written = $true
                Remove-MigContact -ObjectGUID $guid -Directory $directory
                $gone = $false
                try { Get-MigObject -ObjectGUID $guid -Directory $directory | Out-Null } catch { $gone = $true }
                if (-not $gone) { throw 'Verification failed: the contact is still there.' }
                $results.Add((New-MigFixResult $item 'SUCCESS' 'No' '' 'Deleted.'))
            }
        }
        catch {
            $results.Add((New-MigFixResult $item 'FAILED' $(if ($written) { 'POSSIBLY - check it' } else { 'No' }) $_.Exception.Message ''))
        }
    }
    Write-MigCsv -Rows $results.ToArray() -Path $paths.ResultsCsv
    return [pscustomobject]@{ Paths = $paths; Results = $results.ToArray() }
}

function Compare-MigFixList {
    # $true when the two address lists differ (same entries, any order, exact case).
    param([string[]]$A, [string[]]$B)
    $a1 = @($A | Where-Object { $_ }); $b1 = @($B | Where-Object { $_ })
    if ($a1.Count -ne $b1.Count) { return $true }
    return (@($a1 | Where-Object { $b1 -cnotcontains $_ }).Count -gt 0 -or @($b1 | Where-Object { $a1 -cnotcontains $_ }).Count -gt 0)
}

function New-MigFixCsvRow {
    param($Item)
    [pscustomobject]@{
        Status = $Item.Status; Action = $Item.Action; Directory = $Item.Directory; ObjectType = $Item.ObjectType; Name = $Item.Name
        Address = $Item.Address; Holds = $Item.Holds; ProxyAddresses = (@($Item.ProxyAddresses) -join ';')
        AfterProxyAddresses = (@($Item.AfterProxyAddresses) -join ';'); Groups = (@($Item.Groups) -join ';'); Reason = $Item.Reason
        ForRow = $Item.ForRow; ObjectGUID = $Item.ObjectGUID
    }
}

function New-MigFixResult {
    param($Item, [string]$Result, [string]$Partial, [string]$ErrorText, [string]$Note)
    [pscustomobject]@{
        Result = $Result; Action = [string]$Item.Action; Directory = [string]$Item.Directory; ObjectType = [string]$Item.ObjectType; Name = [string]$Item.Name
        Address = [string]$Item.Address; Note = $Note; PartialChange = $Partial; Error = $ErrorText; ObjectGUID = [string]$Item.ObjectGUID
    }
}

# -----------------------------------------------------------------------------
# Undo of a fix
# -----------------------------------------------------------------------------

function Get-MigFixRollbackPlan {
    # Called by Get-SmtpMigrationRollbackPlan for the Fix kinds. Changes nothing.
    param([Parameter(Mandatory = $true)]$Document, [string]$BackupPath, [string[]]$ObjectGUID, [scriptblock]$OnProgress)
    $kind = Get-MigString $Document 'Kind'
    $entries = @($Document.Objects | Where-Object { $null -ne $_ })
    if ($ObjectGUID) { $entries = @($entries | Where-Object { $ObjectGUID -contains $_.ObjectGUID }) }
    foreach ($d in @($entries | ForEach-Object { $(if (Get-MigString $_ 'Directory') { Get-MigString $_ 'Directory' } else { 'AD' }) } | Select-Object -Unique)) { Assert-MigConnected -Directory $d }

    # Only objects the fix actually changed are offered.
    $changed = $null
    if ($BackupPath) {
        $resultsPath = Join-Path (Split-Path -Parent $BackupPath) 'PostChange-Results.csv'
        if (Test-Path -LiteralPath $resultsPath -PathType Leaf) {
            $changed = @{}
            foreach ($r in @(Import-Csv -LiteralPath $resultsPath)) {
                if ($null -eq $r) { continue }
                if ((Get-MigString $r 'Result') -eq 'SUCCESS' -or ((Get-MigString $r 'PartialChange') -and (Get-MigString $r 'PartialChange') -ne 'No')) { $changed[(Get-MigString $r 'ObjectGUID')] = $true }
            }
        }
    }

    $i = 0
    foreach ($entry in $entries) {
        $i++
        Invoke-MigProgress -Callback $OnProgress -Index $i -Total $entries.Count -Text "Comparing $($entry.Name)"
        $directory = $(if (Get-MigString $entry 'Directory') { Get-MigString $entry 'Directory' } else { 'AD' })
        $address = Get-MigString $entry 'Address'
        $backupProxies = [string[]]@(@(Get-MigProp $entry 'ProxyAddresses') | Where-Object { $_ } | ForEach-Object { [string]$_ })
        $row = [ordered]@{
            Directory = $directory; ObjectType = Get-MigString $entry 'ObjectType'; Name = Get-MigString $entry 'Name'; SamAccountName = Get-MigString $entry 'SamAccountName'
            Status = ''; CurrentPrimarySMTP = ''; RestorePrimarySMTP = ((@(Get-MigPrimarySmtp -ProxyAddresses $backupProxies) -join ', ') -replace '^SMTP:', '')
            AddressesToRemove = ''; AddressesToRestore = ''; Kind = $kind; Address = $address; Note = ''; ObjectGUID = Get-MigString $entry 'ObjectGUID'
            BackupProxyAddresses = $backupProxies; CurrentProxyAddresses = [string[]]@(); Contact = Get-MigProp $entry 'Contact'
        }
        $emitRow = { [pscustomobject]$row }
        if ($null -ne $changed -and -not $changed.ContainsKey($row.ObjectGUID)) {
            $row.Status = 'NOT CHANGED BY RUN'; $row.Note = 'The fix did not change this object, so it is left alone.'
            & $emitRow; continue
        }
        if ($backupProxies.Count -eq 0 -or @($backupProxies | Where-Object { $_ -notmatch '^[^\s:@{}]+:\S' }).Count) {
            $row.Status = 'BLOCKED'; $row.Note = "The backup file's address list for this object cannot be read. Nothing will be restored for it."
            & $emitRow; continue
        }

        if ($kind -eq 'FixRemoveAddress') {
            try { $obj = Get-MigObject -ObjectGUID $row.ObjectGUID -Directory $directory }
            catch { $row.Status = 'NOT FOUND'; $row.Note = $_.Exception.Message; & $emitRow; continue }
            $current = [string[]]@(Get-MigProxyList -AdObject $obj)
            $row.CurrentProxyAddresses = $current
            $row.CurrentPrimarySMTP = (@(Get-MigPrimarySmtp -ProxyAddresses $current) -join ', ') -replace '^SMTP:', ''
            if (@($current | Where-Object { $_ -imatch '^smtp:' -and $_.Substring(5) -ieq $address }).Count) { $row.Status = 'UNCHANGED'; $row.Note = "It has $address again already."; & $emitRow; continue }
            $row.AddressesToRestore = "smtp:$address"
            $owners = @(Get-MigConflicts -Addresses @($address) -ExcludeObjectGUID $row.ObjectGUID -Directory $directory)
            if ($owners.Count) { $row.Status = 'BLOCKED'; $row.Note = "$address is used by something else now, so it cannot be put back: $($owners -join ' | ')"; & $emitRow; continue }
            $row.Status = 'RESTORE'; $row.Note = "$address is added back to it. Its other addresses are left as they are now."
            & $emitRow; continue
        }

        # FixDeleteContact
        $found = $true
        try { Get-MigObject -ObjectGUID $row.ObjectGUID -Directory $directory | Out-Null } catch { $found = $false }
        if ($found) { $row.Status = 'UNCHANGED'; $row.Note = 'The contact is still there.'; & $emitRow; continue }
        $contact = Get-MigProp $entry 'Contact'
        if ($null -eq $contact) { $row.Status = 'BLOCKED'; $row.Note = 'The backup does not hold the contact''s details.'; & $emitRow; continue }
        $smtp = @($backupProxies | Where-Object { $_ -imatch '^smtp:' } | ForEach-Object { $_.Substring(5) })
        $row.AddressesToRestore = ($backupProxies -join '; ')
        $owners = @(Get-MigConflicts -Addresses $smtp -ExcludeObjectGUID $row.ObjectGUID -Directory $directory)
        if ($owners.Count) { $row.Status = 'BLOCKED'; $row.Note = "Its addresses are used by something else now, so it cannot be made again: $($owners -join ' | ')"; & $emitRow; continue }
        $row.Status = 'RESTORE'
        $groups = @(@(Get-MigProp $contact 'Groups') | Where-Object { $_ })
        $row.Note = "The contact is made again with its name, addresses$(if ($groups.Count) { " and $($groups.Count) group(s)" }). It is a new object with a new ID."
        & $emitRow
    }
}

function Invoke-MigFixRollbackItem {
    # Called by Invoke-SmtpMigrationRollback for the Fix kinds. Re-checks, writes, verifies.
    param([Parameter(Mandatory = $true)]$Item)
    $kind = Get-MigString $Item 'Kind'
    $directory = Get-MigString $Item 'Directory'
    $guid = Get-MigString $Item 'ObjectGUID'
    $address = Get-MigString $Item 'Address'
    if ($kind -eq 'FixRemoveAddress') {
        $now = Get-MigObject -ObjectGUID $guid -Directory $directory
        $nowProxies = [string[]]@(Get-MigProxyList -AdObject $now)
        if (Compare-MigFixList $nowProxies ([string[]]@($Item.CurrentProxyAddresses))) { throw 'The object changed after the undo preview. Nothing was written. Preview the backup again.' }
        $owners = @(Get-MigConflicts -Addresses @($address) -ExcludeObjectGUID $guid -Directory $directory)
        if ($owners.Count) { throw "$address is used by something else now: $($owners -join ' | '). Nothing was written." }
        $target = [string[]]@($nowProxies + "smtp:$address")
        Set-MigProxyAndMail -ObjectGUID $guid -Directory $directory -ProxyAddresses $target -Mail (Get-MigString $now 'mail')
        $verify = [string[]]@(Get-MigProxyList -AdObject (Get-MigObject -ObjectGUID $guid -Directory $directory))
        if (-not (@($verify | Where-Object { $_ -imatch '^smtp:' -and $_.Substring(5) -ieq $address }).Count)) { throw "Verification failed: $address is not on it." }
        return [pscustomobject]@{ ObjectGUID = $guid; Note = "Put back $address." }
    }

    # FixDeleteContact: make the contact again from the backup.
    $found = $true
    try { Get-MigObject -ObjectGUID $guid -Directory $directory | Out-Null } catch { $found = $false }
    if ($found) { throw 'The contact is still there. Nothing was written.' }
    $contact = Get-MigProp $Item 'Contact'
    if ($null -eq $contact) { throw 'The backup does not hold the contact''s details. Nothing was written.' }
    $smtp = @(@(Get-MigProp $Item 'BackupProxyAddresses') | Where-Object { $_ -imatch '^smtp:' } | ForEach-Object { ([string]$_).Substring(5) })
    $owners = @(Get-MigConflicts -Addresses $smtp -ExcludeObjectGUID $guid -Directory $directory)
    if ($owners.Count) { throw "Its addresses are used by something else now: $($owners -join ' | '). Nothing was written." }
    $made = New-MigContact -Contact $contact -Directory $directory
    $verify = Get-MigObject -ObjectGUID $made.ObjectGUID -Directory $directory
    $want = [string[]]@(@(Get-MigProp $Item 'BackupProxyAddresses') | ForEach-Object { [string]$_ })
    $have = [string[]]@(Get-MigProxyList -AdObject $verify)
    if ($directory -eq 'EXO') { $want = [string[]]@($want | Where-Object { $_ -imatch '^smtp:' }); $have = [string[]]@($have | Where-Object { $_ -imatch '^smtp:' }) }
    $missing = @($want | Where-Object { $have -inotcontains $_ })
    if ($missing.Count) { throw "Verification failed: the new contact is missing $($missing -join '; ')." }
    $note = "Made again as a new object ($($made.ObjectGUID))."
    if (@($made.GroupsFailed).Count) { $note += " Could not add it back to: $(@($made.GroupsFailed) -join '; ')." }
    return [pscustomobject]@{ ObjectGUID = $made.ObjectGUID; Note = $note }
}
