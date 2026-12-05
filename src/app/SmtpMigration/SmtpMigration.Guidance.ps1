# =============================================================================
# Fix guidance, candidate lookups, reconciliation, custom reports and
# Entra Connect server detection. Everything in this file is read-only:
# nothing here writes to Active Directory or Exchange.
# Windows PowerShell 3.0 compatible.
# =============================================================================

$script:MigGuidance = @(
    @{
        Key = 'AddressInUse'; Pattern = '^(Address already in use|Proposed (sign-in name|UPN) already in use|Routing address already in use)'
        Title = 'The new address already belongs to something else'
        Meaning = 'Two objects cannot share an address or sign-in name. Another user, group or contact already has the address this account would get, so the account was skipped to protect both.'
        Checked = 'Every proxy address, mail value and sign-in name in Active Directory (and cloud-only objects when Exchange Online is connected).'
        Steps = @(
            'Click "Show who has it" to see the other object.',
            'If the other object only has the address as one of its other addresses, click "Remove this address from it". If it is an old or duplicate contact (for example one for the same person), click "Delete this contact". Both save a backup first, ask you to confirm and can be undone on the Undo page.',
            'If both are real, give this account a different address under "Use a different address" below. No CSV edit is needed.',
            'Run the check again (the buttons here do it for you).'
        )
        Action = 'ShowOwner'
    },
    @{
        Key = 'ListClash'; Pattern = 'clashes inside this list'
        Title = 'Two rows in your list would get the same address'
        Meaning = 'An earlier row in this list was already promised this address or sign-in name, so this row was skipped.'
        Checked = 'The new addresses and sign-in names of every READY row above this one.'
        Steps = @(
            'Decide which account should have the address.',
            'For the other one, type a different address under "Use a different address" below, or leave it out of this run.',
            'Run the check again (the button here does it for you).'
        )
        Action = ''
    },
    @{
        Key = 'AlreadyDone'; Pattern = '^Already (migrated|routed|has the routing)'
        Title = 'Already done: nothing to change'
        Meaning = 'This account already has what the run would give it, usually because an earlier run or batch changed it.'
        Checked = 'The current primary address, sign-in name or routing address of the account.'
        Steps = @('No action is needed. You can leave it in the list; it is skipped every time.')
        Action = ''
    },
    @{
        Key = 'PrimaryCount'; Pattern = '^Expected exactly one primary'
        Title = 'The account does not have exactly one primary address'
        Meaning = 'Every mail-enabled object needs one primary address, written as uppercase "SMTP:" in proxyAddresses. This one has none or several, so the tool cannot tell which address to replace.'
        Checked = 'The proxyAddresses attribute of the account.'
        Steps = @(
            'Open the account in Active Directory Users and Computers (View > Advanced Features), Attribute Editor tab, proxyAddresses. In Exchange Online, open the mailbox, Email addresses.',
            'Make exactly one entry start with uppercase "SMTP:". Change the others to lowercase "smtp:". If there are none, add "SMTP:" followed by the current address.',
            'Run the check again.'
        )
        Action = ''
    },
    @{
        Key = 'OtherDomain'; Pattern = 'does not use @'
        Title = 'The account is on a different domain'
        Meaning = 'The primary address or sign-in name is not on the old domain you chose, so this run does not apply to it.'
        Checked = 'The domain part of the current primary address or sign-in name.'
        Steps = @(
            'If that is expected, no action is needed.',
            'If this account should be changed too, run a separate check with its current domain as the old domain.'
        )
        Action = ''
    },
    @{
        Key = 'Ambiguous'; Pattern = '^More than one object matched'
        Title = 'The name matches more than one account'
        Meaning = 'Several accounts match what was typed, so the tool will not guess.'
        Checked = 'Logon name, sign-in name, email address and display name, in that order.'
        Steps = @(
            'Click "Show matching accounts" to see them.',
            'Pick the right one and click "Use this account". Its logon name replaces the name in your list (for a CSV, it is copied so you can paste it into the file).',
            'Run the check again.'
        )
        Action = 'PickAccount'
    },
    @{
        Key = 'NotFound'; Pattern = '^No matching user or group'
        Title = 'No account was found'
        Meaning = 'Nothing in the directory matches what was typed. It may be misspelled, or the account may live in the other directory (cloud-only accounts are in Exchange Online, not Active Directory).'
        Checked = 'Logon name, sign-in name, email address and display name.'
        Steps = @(
            'Click "Find close matches" to search for similar names.',
            'If you find it, click "Use this account". Otherwise correct the spelling in your list.',
            'For a cloud-only mailbox or group, choose "Exchange Online (cloud-only)" in Step 2 and check again.'
        )
        Action = 'CloseMatches'
    },
    @{
        Key = 'Duplicate'; Pattern = '^Duplicate:'
        Title = 'The same account is in the list twice'
        Meaning = 'An earlier row already covers this account, so this row is ignored.'
        Checked = 'The account each row resolves to.'
        Steps = @('No action is needed. Remove the extra row if you want a tidy list.')
        Action = ''
    },
    @{
        Key = 'MarkedNo'; Pattern = '^Marked Migrate='
        Title = 'Left out by your list'
        Meaning = 'The Migrate column in your CSV says not to change this account.'
        Checked = 'The Migrate column of the CSV.'
        Steps = @('To include it, change Migrate to Yes in the CSV and run the check again.')
        Action = ''
    },
    @{
        Key = 'LeftOut'; Pattern = 'Excluded by the operator'
        Title = 'Left out by you for this run'
        Meaning = 'You left this account out with "Leave out selected" or "Only the first".'
        Checked = ''
        Steps = @('To include it again, select the row and click "Put back selected".')
        Action = ''
    },
    @{
        Key = 'NotAccepted'; Pattern = 'not on an accepted domain'
        Title = 'The new domain is not set up in Microsoft 365'
        Meaning = 'Exchange Online only accepts addresses on domains that have been added and verified in the tenant.'
        Checked = 'The accepted domains of the connected Microsoft 365 tenant.'
        Steps = @(
            'In the Microsoft 365 admin center, open Settings > Domains and add and verify the new domain.',
            'Reconnect to Exchange Online (Connect page) and run the check again.'
        )
        Action = ''
    },
    @{
        Key = 'BadAddress'; Pattern = 'is not a valid email address|cannot be used as the first part|cannot be used to build a routing address|Could not work out a new UPN'
        Title = 'The address cannot be built'
        Meaning = 'The current or new address contains something an email address cannot have (a space, a missing part, or a character that is not allowed).'
        Checked = 'The format of the current address and of the address the run would create.'
        Steps = @(
            'Type the exact address you want under "Use a different address" below (or give it in a NewEmailAddress column of your CSV), or correct the address on the account.',
            'Run the check again (the button here does it for you).'
        )
        Action = ''
    },
    @{
        Key = 'RecipientType'; Pattern = "^Recipient type|Groups (are not changed|do not use)"
        Title = 'This kind of object is not changed by this option'
        Meaning = 'The option you chose does not apply to this type of recipient.'
        Checked = 'The recipient type of the object.'
        Steps = @('No action is needed, or choose a change in Step 2 that applies to this type of object.')
        Action = ''
    },
    @{
        Key = 'Synced'; Pattern = '^Synced from on-premises AD'
        Title = 'This account is managed in Active Directory'
        Meaning = 'Exchange Online cannot edit accounts that are synced from on-premises Active Directory.'
        Checked = 'Whether the Exchange Online recipient is directory-synced.'
        Steps = @('Choose "Active Directory (synced)" in Step 2 and run the check there. The change reaches Microsoft 365 with the next sync.')
        Action = ''
    },
    @{
        Key = 'TargetOutside'; Pattern = 'points somewhere other than Microsoft 365|does not point to Microsoft 365'
        Title = 'Mail for this account is forwarded somewhere else'
        Meaning = 'The targetAddress points outside Microsoft 365, for example to an external mailbox. Replacing it would send that person''s mail to the wrong place, so it is left alone.'
        Checked = 'The targetAddress attribute of the account.'
        Steps = @(
            'Confirm where this person''s mail should really go.',
            'If it belongs in Microsoft 365, clear targetAddress on the account by hand (Attribute Editor) and run the check again.',
            'If the forwarding is correct, no action is needed.'
        )
        Action = ''
    },
    @{
        Key = 'OnPremMailbox'; Pattern = 'still has an on-premises mailbox|no on-premises mailbox|no targetAddress to remove'
        Title = 'The mailbox is not where this option expects it'
        Meaning = 'Hybrid routing options only apply to mailboxes in a particular place (on-premises or Microsoft 365). This one is in the other place.'
        Checked = 'Whether the account has an on-premises mailbox database and a targetAddress.'
        Steps = @('Read the reason for which case applies. Usually no action is needed, or the mailbox should be moved with a migration batch, which sets the routing for you.')
        Action = ''
    },
    @{
        Key = 'MoveExists'; Pattern = 'mailbox move exists'
        Title = 'A mailbox move is in progress for this account'
        Meaning = 'Exchange manages routing during a move. Changing it now could break the move.'
        Checked = 'The mailbox move status on the account.'
        Steps = @(
            'Wait for the move to finish, or remove the move request in the Exchange admin center.',
            'Run the check again.'
        )
        Action = ''
    },
    @{
        Key = 'LookupFailed'; Pattern = '^Lookup failed'
        Title = 'The directory could not be read for this row'
        Meaning = 'The lookup itself failed, for example because the connection dropped, a time-out occurred or the account lacks permission. Nothing was changed.'
        Checked = ''
        Steps = @(
            'Read the rest of the reason for the exact error.',
            'Reconnect on the Connect page and run the check again.',
            'If it keeps failing for the same row, check the account by hand and send the activity log to whoever supports this tool.'
        )
        Action = ''
    },
    @{
        Key = 'ChosenAddress'; Pattern = 'chosen in How to fix'
        Title = 'This account gets the address chosen in How to fix'
        Meaning = 'This is a note. Instead of the address the check would work out, this account gets the address that was typed in How to fix. Any extra new address that something else already holds is left off. The account is only changed when you apply.'
        Checked = 'That the chosen address is a valid address on an accepted domain and that nothing else has it.'
        Steps = @('No action is needed if this is the address you want.', 'To go back to the usual address, open How to fix for this row and click "Stop using this address".')
        Action = ''
    },
    @{
        Key = 'PolicyNote'; Pattern = 'email address policy'
        Title = 'An Exchange email address policy applies to this account'
        Meaning = 'This is a note, not a problem. The account will be changed. If an on-premises Exchange address policy also stamps addresses, it could change the primary address back the next time the policy is applied.'
        Checked = 'Whether the account follows an Exchange email address policy.'
        Steps = @(
            'Before a large run, update the Exchange email address policy so its primary address template uses the new domain.',
            'Or turn the policy off for this recipient (Exchange: untick "Automatically update email addresses based on the email address policy applied to this recipient").'
        )
        Action = ''
    },
    @{
        Key = 'ReplaceTarget'; Pattern = '^Note: replaces the current targetAddress'
        Title = 'The current routing address will be replaced'
        Meaning = 'This is a note. The account will be changed, and the old targetAddress is saved in the backup so Undo can restore it.'
        Checked = 'The current targetAddress.'
        Steps = @('No action is needed if the new routing address is what you expect.')
        Action = ''
    }
)

function Get-SmtpMigrationFixGuidance {
    <#
    .SYNOPSIS
        Explains a row of the check in plain words: what the reason means, what was checked
        and how to fix it. Read-only.
    .OUTPUTS
        Key, Title, Meaning, Checked, Steps (string[]), Action ('', ShowOwner, PickAccount or CloseMatches), Reason.
    #>
    param([Parameter(Mandatory = $true)][AllowNull()]$Row)

    $status = Get-MigString $Row 'Status'
    $result = Get-MigString $Row 'Result'
    $reason = Get-MigString $Row 'Reason'
    if (-not $reason) { $reason = Get-MigString $Row 'Error' }
    if (-not $reason) { $reason = Get-MigString $Row 'Note' }

    $make = {
        param($Key, $Title, $Meaning, $Checked, $Steps, $Action)
        [pscustomobject]@{ Key = $Key; Title = $Title; Meaning = $Meaning; Checked = $Checked; Steps = [string[]]@($Steps); Action = $Action; Reason = $reason }
    }

    if ($null -eq $Row) { return (& $make 'None' 'Select a row' 'Select a row in the list to see what it means and how to fix it.' '' @() '') }

    if ($result -eq 'FAILED') {
        return (& $make 'ApplyFailed' 'The change failed for this account' 'The directory refused the change or the check afterwards did not match. The "Partial change" column says whether anything was written.' 'The account was read again straight after the change.' @(
                'Read the error text for the cause (often permissions, or the account changed since the check).',
                'If "Partial change" is not "No", use the "Undo a run" tab with this run''s PreChange-Backup.json to put the account back, then try again.',
                'In Exchange Online a change can take a minute to show. Check the mailbox again before undoing.'
            ) '')
    }
    if ($result -eq 'SUCCESS') { return (& $make 'Changed' 'Changed and verified' 'The account was changed and read back correctly.' 'The account was read again straight after the change.' @('No action is needed. For Active Directory, the change reaches Microsoft 365 with the next sync.') '') }

    foreach ($g in $script:MigGuidance) {
        if ($reason -and $reason -match $g.Pattern) { return (& $make $g.Key $g.Title $g.Meaning $g.Checked $g.Steps $g.Action) }
    }

    if ($status -eq 'READY') { return (& $make 'Ready' 'Ready: this account will be changed' 'Nothing needs fixing. Apply will change this account, after re-checking it.' 'Address conflicts, the primary address and the sign-in name.' @('To leave it out of this run, select it and click "Leave out selected".') '') }
    if ($status -eq 'ERROR') { return (& $make 'Error' 'This row could not be checked' 'An unexpected error stopped the check for this row. Nothing was changed.' '' @('Read the reason for the exact error, fix the cause and run the check again.') '') }
    return (& $make 'Other' 'Skipped' 'This row is not changed by this run. The reason says why.' '' @('Read the reason. If it is not clear, send the activity log to whoever supports this tool.') '')
}

function Get-SmtpMigrationFixCandidates {
    <#
    .SYNOPSIS
        For a skipped row, finds the accounts that help to fix it: the objects that already hold the
        wanted address (ShowOwner), every account matching an ambiguous name (PickAccount), or
        accounts with a similar name (CloseMatches). Read-only.
    .OUTPUTS
        Rows with Why, Name, SamAccountName, Mail, UserPrincipalName, Type and Location. ShowOwner rows
        also carry ObjectGUID, Directory and Address, which How to fix uses to offer a fix on that object.
    #>
    param(
        [Parameter(Mandatory = $true)]$Row,
        [Parameter(Mandatory = $true)][ValidateSet('ShowOwner', 'PickAccount', 'CloseMatches')][string]$Action
    )

    $directory = Get-MigString $Row 'Directory'
    if (-not $directory) { $directory = 'AD' }
    $seen = @{}
    $emit = {
        param($Object, [string]$Why, [string]$Address)
        $guid = Get-MigString $Object 'ObjectGUID'
        $key = "$guid|$Why"
        if ($seen.ContainsKey($key)) { return }
        $seen[$key] = $true
        $out = [ordered]@{
            Why               = $Why
            Name              = Get-MigString $Object 'Name'
            SamAccountName    = Get-MigString $Object 'sAMAccountName'
            Mail              = Get-MigString $Object 'mail'
            UserPrincipalName = Get-MigString $Object 'UserPrincipalName'
            Type              = Get-MigString $Object 'ObjectClass'
            Location          = Get-MigString $Object 'DistinguishedName'
        }
        if ($Address) {
            $out['ObjectGUID'] = $guid
            $out['Directory'] = Get-MigString $Object 'Directory'
            $out['Address'] = $Address
        }
        [pscustomobject]$out
    }

    if ($Action -eq 'ShowOwner') {
        $own = Get-MigString $Row 'ObjectGUID'
        $wanted = New-Object System.Collections.Generic.List[string]
        foreach ($n in @('ProposedPrimarySMTP', 'ProposedUPN')) { $v = Get-MigString $Row $n; if ($v -and -not $wanted.Contains($v)) { $wanted.Add($v) } }
        foreach ($a in @((Get-MigString $Row 'NewAliases') -split '[;,]\s*')) { $a = $a.Trim(); if ($a -and -not $wanted.Contains($a)) { $wanted.Add($a) } }
        # Addresses named in the reason itself ("x@y is already used by ...").
        foreach ($m in [regex]::Matches((Get-MigString $Row 'Reason'), '[A-Za-z0-9._%+''-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}')) { if (-not $wanted.Contains($m.Value)) { $wanted.Add($m.Value) } }
        $where = @($directory)
        if ($directory -eq 'AD' -and $script:Cloud.Connected) { $where += 'EXO' }
        foreach ($address in $wanted) {
            foreach ($d in $where) {
                foreach ($o in @(Find-MigAddressOwner -Address $address -Directory $d)) {
                    if ($own -and (Get-MigString $o 'ObjectGUID') -eq $own) { continue }
                    & $emit $o "Has $address" $address
                }
            }
        }
        return
    }

    $identifier = Get-MigString $Row 'InputIdentifier'
    if (-not $identifier) { return }

    if ($directory -eq 'EXO') {
        foreach ($o in @(Find-MigCloudRecipient -By Name -Value $identifier)) { & $emit $o "Matches '$identifier'" }
        if ($identifier -match '@') { foreach ($o in @(Find-MigCloudRecipient -By Address -Value $identifier)) { & $emit $o "Has $identifier" } }
        return
    }

    $terms = New-Object System.Collections.Generic.List[string]
    $terms.Add($identifier)
    if ($Action -eq 'CloseMatches') {
        # Also try each word of the name ("jon smith" finds "John Smith" through "smith").
        $local = ($identifier -split '@')[0]
        foreach ($part in @($local -split '[\s._,-]+')) { if ($part.Length -ge 3 -and -not $terms.Contains($part)) { $terms.Add($part) } }
    }
    foreach ($term in $terms) {
        foreach ($hit in @(Find-SmtpMigrationAccountsByName -Names @($term))) {
            if ($hit.Matches -eq 0) { continue }
            $key = "$($hit.SamAccountName)|$($hit.Mail)"
            if ($seen.ContainsKey($key)) { continue }
            $seen[$key] = $true
            [pscustomobject]@{
                Why = "Matches '$term'"; Name = $hit.Name; SamAccountName = $hit.SamAccountName; Mail = $hit.Mail
                UserPrincipalName = $hit.UserPrincipalName; Type = 'user'; Location = $hit.OU
            }
        }
        foreach ($by in @('SamAccountName', 'Name', 'mail')) {
            foreach ($o in @(Find-MigGroup -By $by -Value $term)) { & $emit $o "Matches '$term'" }
        }
    }
}

# -----------------------------------------------------------------------------
# Reconciliation: Active Directory compared with Exchange Online, after a sync
# -----------------------------------------------------------------------------

function Get-MigSmtpAddresses {
    # Lowercase SMTP addresses (without the prefix) of an object.
    param($Object)
    @(Get-MigProxyList -AdObject $Object | Where-Object { $_ -imatch '^smtp:' } | ForEach-Object { $_.Substring(5).ToLowerInvariant() })
}

function Get-MigCloudCounterpart {
    # The Exchange Online recipient for an on-premises account, looked up by address.
    param($AdObject, [string[]]$Addresses)
    if ($script:Fake) {
        $guid = Get-MigString $AdObject 'ObjectGUID'
        if ($script:Fake.ContainsKey('CloudView') -and $script:Fake.CloudView.ContainsKey($guid)) { return $script:Fake.CloudView[$guid] }
        # The demo has no real sync: Microsoft 365 is shown as already holding what AD holds.
        return (Copy-MigFakeObject -InputObject $AdObject)
    }
    foreach ($a in @($Addresses)) {
        if (-not $a) { continue }
        $hit = @(Find-MigCloudRecipient -By Address -Value $a)
        if ($hit.Count -gt 0) { return $hit[0] }
    }
    return $null
}

function Set-SmtpMigrationFakeCloudView {
    <#
    .SYNOPSIS
        Tests and demo only: what Exchange Online "shows" for an on-premises account
        ($null = not found). Without it the fake cloud mirrors Active Directory.
    #>
    param([Parameter(Mandatory = $true)][string]$ObjectGUID, [AllowNull()]$Object)
    Assert-MigFake
    if (-not $script:Fake.ContainsKey('CloudView')) { $script:Fake['CloudView'] = @{} }
    $script:Fake.CloudView[$ObjectGUID] = $Object
}

function Get-SmtpMigrationReconciliation {
    <#
    .SYNOPSIS
        Compares each on-premises account of a run with what Exchange Online shows for it:
        primary address, aliases and sign-in name. Run it after the directory sync. Read-only.
    .PARAMETER Rows
        Rows of a check (plan) or of the results. Only Active Directory rows with an object are compared.
    .OUTPUTS
        Status (OK, WARN, NOT FOUND, ERROR), Result, Name, the AD and Microsoft 365 values, and Detail.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][AllowNull()][object[]]$Rows,
        [scriptblock]$OnProgress
    )
    Assert-MigConnected -Directory AD
    Assert-MigConnected -Directory EXO

    $list = @($Rows | Where-Object { $null -ne $_ -and (Get-MigString $_ 'ObjectGUID') -and (Get-MigString $_ 'Directory') -ne 'EXO' })
    $done = @{}
    $i = 0
    foreach ($row in $list) {
        $i++
        $guid = Get-MigString $row 'ObjectGUID'
        if ($done.ContainsKey($guid)) { continue }
        $done[$guid] = $true
        $name = Get-MigString $row 'Name'
        Invoke-MigProgress -Callback $OnProgress -Index $i -Total $list.Count -Text "Comparing $name"

        $out = [ordered]@{
            Status = 'OK'; Result = 'Match'; Name = $name; Type = Get-MigString $row 'ObjectType'
            AdPrimary = ''; CloudPrimary = ''; AdSignIn = ''; CloudSignIn = ''; MissingInCloud = ''; ExtraInCloud = ''; Detail = ''; ObjectGUID = $guid
        }
        try {
            $ad = Get-MigObject -ObjectGUID $guid -Directory AD
            $adPrimary = (@(Get-MigPrimarySmtp -ProxyAddresses @(Get-MigProxyList -AdObject $ad)) | Select-Object -First 1)
            $adPrimary = ([string]$adPrimary) -replace '^(?i)smtp:', ''
            $adAll = @(Get-MigSmtpAddresses $ad)
            $out.AdPrimary = $adPrimary
            $isGroup = (Get-MigString $ad 'ObjectClass') -eq 'group'
            $adUpn = $(if ($isGroup) { '' } else { Get-MigString $ad 'UserPrincipalName' })
            $out.AdSignIn = $adUpn

            $tryList = New-Object System.Collections.Generic.List[string]
            foreach ($a in @($adPrimary, (Get-MigString $row 'CurrentPrimarySMTP'), (Get-MigString $row 'OldPrimarySMTP')) + $adAll) { if ($a -and -not $tryList.Contains($a)) { $tryList.Add($a) } }
            $cloud = Get-MigCloudCounterpart -AdObject $ad -Addresses $tryList
            if ($null -eq $cloud) {
                $out.Status = 'NOT FOUND'; $out.Result = 'Not in Microsoft 365'
                $out.Detail = 'No Exchange Online recipient has any of this account''s addresses. It may not be synced or mail-enabled in Microsoft 365.'
                [pscustomobject]$out
                continue
            }

            $cloudPrimary = (@(Get-MigPrimarySmtp -ProxyAddresses @(Get-MigProxyList -AdObject $cloud)) | Select-Object -First 1)
            $cloudPrimary = ([string]$cloudPrimary) -replace '^(?i)smtp:', ''
            $cloudAll = @(Get-MigSmtpAddresses $cloud)
            $cloudUpn = $(if ($isGroup) { '' } else { Get-MigString $cloud 'UserPrincipalName' })
            $out.CloudPrimary = $cloudPrimary
            $out.CloudSignIn = $cloudUpn

            # Microsoft 365 adds its own onmicrosoft.com addresses; those are not differences.
            $missing = @($adAll | Where-Object { $cloudAll -notcontains $_ })
            $extra = @($cloudAll | Where-Object { $adAll -notcontains $_ -and $_ -notmatch '\.onmicrosoft\.com$' })
            $out.MissingInCloud = $missing -join '; '
            $out.ExtraInCloud = $extra -join '; '

            $problems = New-Object System.Collections.Generic.List[string]
            if ($cloudPrimary -ine $adPrimary) { $problems.Add("Primary address differs (Microsoft 365 has '$cloudPrimary').") }
            if ($missing.Count -gt 0) { $problems.Add("$($missing.Count) address(es) are not in Microsoft 365 yet.") }
            if ($extra.Count -gt 0) { $problems.Add("$($extra.Count) address(es) exist only in Microsoft 365.") }
            # A sign-in name on a non-routable suffix (for example .local) is never the same in Microsoft 365.
            $routable = $adUpn -and ($adUpn -notmatch '\.(local|lan|internal|corp|home)$')
            if (-not $isGroup -and $routable -and $cloudUpn -and ($cloudUpn -ine $adUpn)) { $problems.Add("Sign-in name differs (Microsoft 365 has '$cloudUpn').") }

            if ($problems.Count -gt 0) {
                $out.Status = 'WARN'
                $out.Result = $(if ($cloudPrimary -ine $adPrimary -or $missing.Count -gt 0) { 'Not synced yet, or different' } else { 'Different' })
                $out.Detail = ($problems -join ' ') + ' If a sync has not run since the change, run a delta sync and compare again.'
            }
        }
        catch {
            $out.Status = 'ERROR'; $out.Result = 'Could not compare'; $out.Detail = $_.Exception.Message
        }
        [pscustomobject]$out
    }
}

# -----------------------------------------------------------------------------
# Custom reports: any list of rows, chosen columns and filters, CSV or HTML
# -----------------------------------------------------------------------------

function ConvertTo-MigHtmlText {
    param($Value)
    if ($null -eq $Value) { return '' }
    $t = [string]$(if ($Value -is [System.Collections.IEnumerable] -and -not ($Value -is [string])) { @($Value) -join '; ' } else { $Value })
    return $t.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;').Replace('"', '&quot;')
}

function Get-SmtpMigrationReportColumns {
    <#
    .SYNOPSIS
        The column names available in a list of rows, in first-seen order.
    #>
    param([AllowEmptyCollection()][AllowNull()][object[]]$Rows)
    $names = New-Object System.Collections.Generic.List[string]
    foreach ($r in @($Rows | Select-Object -First 200)) {
        if ($null -eq $r) { continue }
        foreach ($p in $r.PSObject.Properties) { if (-not $names.Contains($p.Name)) { $names.Add($p.Name) } }
    }
    return [string[]]$names
}

function Get-SmtpMigrationReportColumnLabel {
    <#
    .SYNOPSIS
        The plain-words heading for a column of a report ("CurrentPrimarySMTP" becomes
        "Current address"). A column it does not know is split into words.
    .PARAMETER Columns
        With several columns, returns a table of column name to heading in which no two
        headings are the same.
    #>
    param([Parameter(Mandatory = $true)][AllowEmptyCollection()][string[]]$Columns, [switch]$AsTable)
    $known = @{
        InputIdentifier = 'You entered'; ObjectType = 'Type'; SamAccountName = 'Logon name'
        CurrentPrimarySMTP = 'Current address'; ProposedPrimarySMTP = 'New address'; NewAliases = 'Kept as aliases'
        CurrentMail = 'Current mail field'; ProposedMail = 'New mail field'
        CurrentUPN = 'Current sign-in name'; ProposedUPN = 'New sign-in name'
        CurrentTargetAddress = 'Current routing address'; ProposedTargetAddress = 'New routing address'
        RecipientTypeDetails = 'Mailbox type'; TargetDomain = 'New domain'; ObjectGUID = 'Object ID'
        DistinguishedName = 'Directory path'; BackupProxyAddresses = 'Addresses before the change'
        CurrentAddress = 'Current address'; NewAddress = 'New address'; NewSignIn = 'New sign-in name'
        Line = 'Log line'; To = 'Sent to'; UserPrincipalName = 'Sign-in name'; PrimarySmtpAddress = 'Main address'
    }
    $table = @{}; $used = @{}
    foreach ($c in @($Columns)) {
        if (-not $c -or $table.ContainsKey($c)) { continue }
        if ($known.ContainsKey($c)) { $label = [string]$known[$c] }
        else {
            # "ThisRunStatus" becomes "This run status"; runs of capitals (UPN, SMTP) stay together.
            $words = [regex]::Replace([string]$c, '(?<=[a-z0-9])(?=[A-Z])|(?<=[A-Z])(?=[A-Z][a-z])', ' ')
            $parts = @($words -split ' ' | Where-Object { $_ })
            $label = (@(for ($i = 0; $i -lt $parts.Count; $i++) { if ($i -eq 0 -or $parts[$i] -cmatch '^[A-Z0-9]+$') { $parts[$i] } else { $parts[$i].ToLowerInvariant() } }) -join ' ')
        }
        if ($used.ContainsKey($label.ToLowerInvariant())) { $label = "$label ($c)" }
        $used[$label.ToLowerInvariant()] = $true
        $table[$c] = $label
    }
    if ($AsTable) { return $table }
    return [string[]]@($Columns | Where-Object { $_ } | ForEach-Object { $table[$_] })
}

function Select-SmtpMigrationReportRows {
    <#
    .SYNOPSIS
        Filters rows for a report: by Status/Result values and by text found in any column.
    #>
    param(
        [AllowEmptyCollection()][AllowNull()][object[]]$Rows,
        [AllowEmptyCollection()][AllowNull()][string[]]$Status,
        [AllowEmptyString()][AllowNull()][string]$Contains
    )
    $statusList = @($Status | Where-Object { $_ })
    foreach ($r in @($Rows)) {
        if ($null -eq $r) { continue }
        if ($statusList.Count -gt 0) {
            $s = Get-MigString $r 'Status'
            if (-not $s) { $s = Get-MigString $r 'Result' }
            if ($statusList -notcontains $s) { continue }
        }
        if ($Contains) {
            $found = $false
            foreach ($p in $r.PSObject.Properties) {
                if ($null -ne $p.Value -and ([string]$p.Value).IndexOf($Contains, [System.StringComparison]::OrdinalIgnoreCase) -ge 0) { $found = $true; break }
            }
            if (-not $found) { continue }
        }
        $r
    }
}

function Export-SmtpMigrationCustomReport {
    <#
    .SYNOPSIS
        Saves any list of rows as CSV, a printable self-contained HTML page, PDF, Word (.docx) or
        Excel (.xlsx), with the columns, filters, title and organization name you choose. The app
        writes every format itself, so no Office is needed. Read-only for the directory.
    .OUTPUTS
        Path, Format, Rows (count) and Columns.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][AllowNull()][object[]]$Rows,
        [Parameter(Mandatory = $true)][string]$Path,
        [ValidateSet('Csv', 'Html', 'Pdf', 'Docx', 'Xlsx')][string]$Format = 'Csv',
        [AllowEmptyCollection()][AllowNull()][string[]]$Columns,
        [AllowEmptyCollection()][AllowNull()][string[]]$Status,
        [AllowEmptyString()][AllowNull()][string]$Contains,
        [AllowEmptyString()][AllowNull()][string]$Title,
        [AllowEmptyString()][AllowNull()][string]$Organization,
        [AllowEmptyString()][AllowNull()][string]$Subtitle,
        # Column name to heading (see Get-SmtpMigrationReportColumnLabel). Without it the
        # column names themselves are the headings.
        [hashtable]$Labels
    )

    $all = @(Select-SmtpMigrationReportRows -Rows $Rows -Status $Status -Contains $Contains)
    $available = @(Get-SmtpMigrationReportColumns -Rows $Rows)
    $cols = @($Columns | Where-Object { $_ -and ($available -contains $_) })
    if ($cols.Count -eq 0) { $cols = $available }
    if (-not $Title) { $Title = 'SMTP Migration Utility report' }

    $folder = Split-Path -Parent $Path
    if ($folder -and -not (Test-Path -LiteralPath $folder)) { New-Item -ItemType Directory -Path $folder -Force | Out-Null }

    # Flat text values, so arrays never appear as "System.Object[]".
    $flat = @(foreach ($r in $all) {
            $o = New-Object PSObject
            foreach ($c in $cols) {
                $v = Get-MigProp $r $c
                if ($null -ne $v -and $v -is [System.Collections.IEnumerable] -and -not ($v -is [string])) { $v = @($v) -join '; ' }
                $o | Add-Member -NotePropertyName $c -NotePropertyValue $(if ($null -eq $v) { '' } else { [string]$v })
            }
            $o
        })

    $heads = @{}
    foreach ($c in $cols) { $heads[$c] = $(if ($Labels -and $Labels.ContainsKey($c) -and $Labels[$c]) { [string]$Labels[$c] } else { $c }) }

    if ($Format -eq 'Csv') {
        $named = $flat
        if ($Labels) {
            $named = @(foreach ($r in $flat) {
                    $o = New-Object PSObject
                    foreach ($c in $cols) { $o | Add-Member -NotePropertyName $heads[$c] -NotePropertyValue (Get-MigProp $r $c) -Force }
                    $o
                })
        }
        if ($named.Count -gt 0) { $named | Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding UTF8 }
        else { [System.IO.File]::WriteAllText($Path, ((@($cols | ForEach-Object { '"' + ([string]$heads[$_]).Replace('"', '""') + '"' }) -join ',') + "`r`n"), (New-Object System.Text.UTF8Encoding($true))) }
    }
    elseif (@('Pdf', 'Docx', 'Xlsx') -contains $Format) {
        $classOf = {
            param([string]$s)
            if (-not $s) { return '' }
            if (@('READY', 'OK', 'SUCCESS', 'RESTORED', 'PASS', 'RESTORE') -contains $s) { return 'good' }
            if (@('ERROR', 'FAILED', 'BLOCKED', 'NOT FOUND') -contains $s) { return 'bad' }
            if (@('SKIP', 'WARN') -contains $s) { return 'warn' }
            return 'muted'
        }
        $headings = [string[]]@($cols | ForEach-Object { [string]$heads[$_] })
        $table = New-Object System.Collections.Generic.List[object]
        $classes = New-Object System.Collections.Generic.List[string]
        for ($n = 0; $n -lt $flat.Count; $n++) {
            $table.Add([string[]]@($cols | ForEach-Object { [string](Get-MigProp $flat[$n] $_) }))
            $s = Get-MigString $all[$n] 'Status'
            if (-not $s) { $s = Get-MigString $all[$n] 'Result' }
            $classes.Add((& $classOf $s))
        }
        $metaText = "Created $((Get-Date).ToString('yyyy-MM-dd HH:mm')), $($all.Count) row(s)"
        if ($Subtitle) { $metaText += ", $Subtitle" }
        if (@($Status | Where-Object { $_ }).Count -gt 0) { $metaText += ", status: $(@($Status) -join ', ')" }
        if ($Contains) { $metaText += ", containing: $Contains" }
        if ($Format -eq 'Xlsx') { Write-MigXlsxFile -Path $Path -Title $Title -Organization $Organization -Meta $metaText -Headings $headings -Rows $table.ToArray() }
        elseif ($Format -eq 'Docx') { Write-MigDocxFile -Path $Path -Title $Title -Organization $Organization -Meta $metaText -Headings $headings -Rows $table.ToArray() -Classes $classes.ToArray() }
        else { Write-MigPdfFile -Path $Path -Title $Title -Organization $Organization -Meta $metaText -Headings $headings -Rows $table.ToArray() -Classes $classes.ToArray() }
    }
    else {
        $counts = @{}
        foreach ($r in $all) {
            $s = Get-MigString $r 'Status'
            if (-not $s) { $s = Get-MigString $r 'Result' }
            if ($s) { if ($counts.ContainsKey($s)) { $counts[$s]++ } else { $counts[$s] = 1 } }
        }
        $classFor = {
            param([string]$s)
            if (@('READY', 'OK', 'SUCCESS', 'RESTORED', 'PASS', 'RESTORE') -contains $s) { return 'good' }
            if (@('ERROR', 'FAILED', 'BLOCKED', 'NOT FOUND') -contains $s) { return 'bad' }
            if (@('SKIP', 'WARN') -contains $s) { return 'warn' }
            return 'muted'
        }
        $sb = New-Object System.Text.StringBuilder
        [void]$sb.AppendLine('<!DOCTYPE html>')
        [void]$sb.AppendLine('<html lang="en"><head><meta charset="utf-8">')
        [void]$sb.AppendLine("<title>$(ConvertTo-MigHtmlText $Title)</title>")
        [void]$sb.AppendLine('<style>')
        [void]$sb.AppendLine('body{font-family:Segoe UI,Arial,sans-serif;color:#1b2330;margin:32px;font-size:13px}')
        [void]$sb.AppendLine('h1{font-size:22px;margin:0 0 2px}.org{font-size:14px;color:#2b5fd9;font-weight:600;margin:0 0 4px}.meta{color:#5b6577;margin:0 0 16px}')
        [void]$sb.AppendLine('.chips span{display:inline-block;border-radius:12px;padding:3px 10px;margin:0 6px 12px 0;font-weight:600}')
        [void]$sb.AppendLine('table{border-collapse:collapse;width:100%}th{text-align:left;background:#eef1f6;border-bottom:2px solid #d9dee7;padding:6px 8px;white-space:nowrap}')
        [void]$sb.AppendLine('td{border-bottom:1px solid #d9dee7;padding:5px 8px;vertical-align:top;word-break:break-word}')
        [void]$sb.AppendLine('.good{background:#e3f4ea}.bad{background:#fce6e5}.warn{background:#fff3dc}.muted{background:#eef1f6}')
        [void]$sb.AppendLine('tr.good td:first-child{border-left:4px solid #1e7f4f}tr.bad td:first-child{border-left:4px solid #c2312b}tr.warn td:first-child{border-left:4px solid #8a5a08}tr.muted td:first-child{border-left:4px solid #9aa3b2}')
        [void]$sb.AppendLine('tr.good,tr.bad,tr.warn,tr.muted{background:transparent}')
        [void]$sb.AppendLine('@media print{body{margin:10mm;font-size:10px}thead{display:table-header-group}tr{page-break-inside:avoid}}')
        [void]$sb.AppendLine('</style></head><body>')
        if ($Organization) { [void]$sb.AppendLine("<p class=`"org`">$(ConvertTo-MigHtmlText $Organization)</p>") }
        [void]$sb.AppendLine("<h1>$(ConvertTo-MigHtmlText $Title)</h1>")
        $meta = "Created $((Get-Date).ToString('yyyy-MM-dd HH:mm')) &middot; $($all.Count) row(s)"
        if ($Subtitle) { $meta += " &middot; $(ConvertTo-MigHtmlText $Subtitle)" }
        $filters = @()
        if (@($Status | Where-Object { $_ }).Count -gt 0) { $filters += "status: $(ConvertTo-MigHtmlText (@($Status) -join ', '))" }
        if ($Contains) { $filters += "containing: $(ConvertTo-MigHtmlText $Contains)" }
        if ($filters.Count -gt 0) { $meta += " &middot; filtered by $($filters -join '; ')" }
        [void]$sb.AppendLine("<p class=`"meta`">$meta</p>")
        if ($counts.Count -gt 0) {
            [void]$sb.Append('<p class="chips">')
            foreach ($k in @($counts.Keys | Sort-Object)) { [void]$sb.Append("<span class=`"$(& $classFor $k)`">$(ConvertTo-MigHtmlText $k): $($counts[$k])</span>") }
            [void]$sb.AppendLine('</p>')
        }
        [void]$sb.Append('<table><thead><tr>')
        foreach ($c in $cols) { [void]$sb.Append("<th>$(ConvertTo-MigHtmlText $heads[$c])</th>") }
        [void]$sb.AppendLine('</tr></thead><tbody>')
        for ($n = 0; $n -lt $flat.Count; $n++) {
            $s = Get-MigString $all[$n] 'Status'
            if (-not $s) { $s = Get-MigString $all[$n] 'Result' }
            [void]$sb.Append($(if ($s) { "<tr class=`"$(& $classFor $s)`">" } else { '<tr>' }))
            foreach ($c in $cols) { [void]$sb.Append("<td>$(ConvertTo-MigHtmlText (Get-MigProp $flat[$n] $c))</td>") }
            [void]$sb.AppendLine('</tr>')
        }
        [void]$sb.AppendLine('</tbody></table>')
        [void]$sb.AppendLine('<p class="meta" style="margin-top:16px">SMTP Migration Utility</p>')
        [void]$sb.AppendLine('</body></html>')
        [System.IO.File]::WriteAllText($Path, $sb.ToString(), (New-Object System.Text.UTF8Encoding($true)))
    }

    return [pscustomobject]@{ Path = $Path; Format = $Format; Rows = $flat.Count; Columns = [string[]]$cols }
}

# -----------------------------------------------------------------------------
# Entra Connect (Azure AD Connect) sync server detection
# -----------------------------------------------------------------------------

function Get-MigSyncServerFromDescription {
    # The sync service account's description names the server it was installed on.
    param([AllowEmptyString()][AllowNull()][string]$Description)
    if (-not $Description) { return '' }
    $m = [regex]::Match($Description, '(?i)running on computer\s+([A-Za-z0-9._-]+)')
    if ($m.Success) { return $m.Groups[1].Value.TrimEnd('.') }
    return ''
}

function Find-SmtpMigrationSyncServer {
    <#
    .SYNOPSIS
        Looks for the server running Microsoft Entra Connect (Azure AD Connect). It reads the
        description of the sync service accounts (MSOL_..., AAD_...) that the installer creates in
        Active Directory, and checks whether the sync service is installed on this computer. Read-only.
    .OUTPUTS
        One row per server found: Server, Source, Detail. Nothing when none is found.
    #>
    [CmdletBinding()]
    param()
    Assert-MigConnected -Directory AD

    if ($script:Fake) {
        [pscustomobject]@{ Server = 'demo-sync01'; Source = 'Sync account MSOL_0a1b2c3d4e5f'; Detail = 'Demo data: no real server.' }
        return
    }

    $found = @{}
    $emit = {
        param([string]$Server, [string]$Source, [string]$Detail)
        if (-not $Server) { return }
        $key = $Server.ToLowerInvariant()
        if ($found.ContainsKey($key)) { return }
        $found[$key] = $true
        [pscustomobject]@{ Server = $Server; Source = $Source; Detail = $Detail }
    }

    try {
        if (Get-Service -Name 'ADSync' -ErrorAction SilentlyContinue) { & $emit $env:COMPUTERNAME 'This computer' 'The Microsoft Azure AD Sync service (ADSync) is installed here.' }
    }
    catch { }

    $filter = '(&(objectCategory=person)(objectClass=user)(|(sAMAccountName=MSOL_*)(sAMAccountName=AAD_*)))'
    foreach ($account in @(Invoke-MigLdapSearch -Filter $filter -ExtraProperties @('description', 'whenChanged') -SizeLimit 50)) {
        $description = ''
        $extra = Get-MigProp $account 'Extra'
        if ($extra -and $extra.ContainsKey('description')) { $description = [string]$extra['description'] }
        $server = Get-MigSyncServerFromDescription -Description $description
        if ($server) { & $emit $server "Sync account $(Get-MigString $account 'sAMAccountName')" $description }
    }
}

# -----------------------------------------------------------------------------
# Past runs: what "Undo a run" can choose from (read-only)
# -----------------------------------------------------------------------------

function Get-SmtpMigrationRunHistory {
    <#
    .SYNOPSIS
        The runs saved under the reports folder, newest first: one row for every folder that
        holds a PreChange-Backup.json. Reads files only; nothing is changed.
    .OUTPUTS
        When, Type, Where, Accounts, Changed, State, Undone, Folder, BackupPath.
    #>
    param([string]$Root, [int]$Max = 60)
    if (-not $Root -or -not (Test-Path -LiteralPath $Root)) { return }
    $folders = @(Get-ChildItem -LiteralPath $Root -ErrorAction SilentlyContinue | Where-Object { $_.PSIsContainer -and (Test-Path -LiteralPath (Join-Path $_.FullName 'PreChange-Backup.json')) })
    $found = @($folders | ForEach-Object {
            $file = Get-Item -LiteralPath (Join-Path $_.FullName 'PreChange-Backup.json')
            [pscustomobject]@{ Folder = $_.FullName; File = $file.FullName; Time = $file.LastWriteTime }
        } | Sort-Object Time -Descending | Select-Object -First $Max)
    foreach ($f in $found) {
        $kind = 'Addresses'; $count = 0; $where = ''; $demo = $false; $readable = $true
        try {
            $doc = Get-Content -LiteralPath $f.File -Raw | ConvertFrom-Json
            if ($doc.PSObject.Properties['Kind'] -and $doc.Kind) { $kind = [string]$doc.Kind }
            $objects = @($doc.Objects | Where-Object { $_ })
            $count = $objects.Count
            $dirs = @($objects | ForEach-Object { if ($_.PSObject.Properties['Directory']) { [string]$_.Directory } } | Where-Object { $_ } | Sort-Object -Unique)
            $where = $(if ($dirs -contains 'EXO' -and $dirs -contains 'AD') { 'Active Directory and Exchange Online' } elseif ($dirs -contains 'EXO') { 'Exchange Online' } elseif ($dirs.Count) { 'Active Directory' } else { '' })
            $set = $doc.Settings
            if ($set) {
                foreach ($n in @('Mode', 'Server', 'Source', 'Domain')) {
                    if ($set.PSObject.Properties[$n] -and [string]$set.$n -match '(?i)\bdemo\b|^demo') { $demo = $true }
                }
            }
        }
        catch { $readable = $false }
        $type = switch ($kind) {
            'UpnSuffix' { 'Sign-in suffix added' }
            'MailboxType' { 'Mailbox type change' }
            'FixRemoveAddress' { 'Address removed (How to fix)' }
            'FixDeleteContact' { 'Contact deleted (How to fix)' }
            default { 'Address change' }
        }
        $changed = ''
        $results = Join-Path $f.Folder 'PostChange-Results.csv'
        $applied = ($kind -eq 'UpnSuffix')
        if (Test-Path -LiteralPath $results) {
            $applied = $true
            try { $changed = [string]@(Import-Csv -LiteralPath $results | Where-Object { $_.Result -eq 'SUCCESS' }).Count } catch { $changed = '?' }
        }
        elseif ($kind -eq 'UpnSuffix') { $changed = [string]$count }
        $undo = @(Get-ChildItem -LiteralPath $f.Folder -Filter 'Rollback-Results-*.csv' -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1)
        $status = $(if (-not $readable) { 'Backup cannot be read' } elseif ($undo.Count) { "Undone $($undo[0].LastWriteTime.ToString('g'))" } elseif ($applied) { 'Applied' } else { 'Checked only, nothing applied' })
        [pscustomobject]@{
            When       = $f.Time.ToString('g')
            Type       = $type
            Where      = $(if ($demo) { 'Demo' } elseif ($where) { $where } else { 'Real' })
            Accounts   = $count
            Changed    = $changed
            State      = $status
            Undone     = [bool]$undo.Count
            Folder     = (Split-Path -Leaf $f.Folder)
            BackupPath = $f.File
        }
    }
}

# -----------------------------------------------------------------------------
# Sign-in safety: managed, federated or unknown domains; Entra Cloud Sync (read-only)
# -----------------------------------------------------------------------------

$script:DomainSignInCache = @{}

function ConvertTo-MigDomainSignIn {
    # Turns Microsoft's public "user realm" answer for a domain into Type and Detail.
    param([string]$Domain, $Data)
    $type = 'NotChecked'; $detail = ''
    if ($Data) {
        $ns = [string](Get-MigProp $Data 'NameSpaceType')
        if (@('Managed', 'Federated', 'Unknown') -contains $ns) { $type = $ns }
        if ($type -eq 'Federated') {
            $url = [string](Get-MigProp $Data 'AuthURL')
            if ($url) { try { $detail = ([uri]$url).Host } catch { $detail = '' } }
            if (-not $detail) { $detail = [string](Get-MigProp $Data 'FederationBrandName') }
        }
    }
    [pscustomobject]@{ Domain = $Domain; Type = $type; Detail = $detail }
}

function Get-SmtpMigrationDomainSignIn {
    <#
    .SYNOPSIS
        How Microsoft 365 signs people in on a domain: Managed (cloud password), Federated (your own
        sign-in service, such as AD FS), Unknown (not a verified domain in any tenant) or NotChecked
        (Microsoft could not be reached). Asks Microsoft's public sign-in service about the domain
        name only: no sign-in, no account names. Read-only. The demo directory never goes online.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Domain, [switch]$Refresh, [int]$TimeoutMs = 6000)
    $d = ([string]$Domain).Trim().ToLowerInvariant()
    if ($d -notmatch '^[a-z0-9]([a-z0-9.-]*[a-z0-9])?$') { return (ConvertTo-MigDomainSignIn -Domain $d -Data $null) }
    if ($script:Fake) {
        $type = 'Managed'
        if ($script:Fake.ContainsKey('DomainSignIn') -and $script:Fake.DomainSignIn.ContainsKey($d)) { $type = [string]$script:Fake.DomainSignIn[$d] }
        return [pscustomobject]@{ Domain = $d; Type = $type; Detail = $(if ($type -eq 'Federated') { 'sts.example.org' } else { '' }) }
    }
    if (-not $Refresh -and $script:DomainSignInCache.ContainsKey($d)) { return $script:DomainSignInCache[$d] }
    $data = $null
    $response = $null
    try {
        try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]3072 } catch { }
        $request = [System.Net.WebRequest]::Create("https://login.microsoftonline.com/common/userrealm/user@$d" + '?api-version=2.1')
        $request.Timeout = $TimeoutMs
        $request.ReadWriteTimeout = $TimeoutMs
        $request.UserAgent = 'SmtpMigrationUtility'
        $response = $request.GetResponse()
        $reader = New-Object System.IO.StreamReader($response.GetResponseStream())
        try { $text = $reader.ReadToEnd() } finally { $reader.Dispose() }
        if ($text) { $data = $text | ConvertFrom-Json }
    }
    catch { $data = $null }
    finally { if ($response) { try { $response.Close() } catch { } } }
    $info = ConvertTo-MigDomainSignIn -Domain $d -Data $data
    $script:DomainSignInCache[$d] = $info
    return $info
}

function Get-SmtpMigrationSignInWarnings {
    <#
    .SYNOPSIS
        Plain-words warnings about sign-in for a planned change, from how the old and the new
        domain sign in (see Get-SmtpMigrationDomainSignIn). Read-only; returns nothing when
        there is nothing to warn about. Each warning has Level (Warning or Note), Title and Text.
    #>
    [CmdletBinding()]
    param(
        [string]$OldDomain, [string]$NewDomain,
        [ValidateSet('AD', 'EXO')][string]$Directory = 'AD',
        [bool]$ChangesUpn = $false,
        [string]$OldType, [string]$NewType, [string]$NewDetail
    )
    if (-not $NewDomain) { return }
    if (-not $NewType) { $n = Get-SmtpMigrationDomainSignIn -Domain $NewDomain; $NewType = $n.Type; $NewDetail = $n.Detail }
    if (-not $OldType -and $OldDomain) { $OldType = (Get-SmtpMigrationDomainSignIn -Domain $OldDomain).Type }
    $make = { param($Level, $Title, $Text) [pscustomobject]@{ Level = $Level; Title = $Title; Text = $Text } }
    $service = $(if ($NewDetail) { " ($NewDetail)" } else { '' })

    if (-not $ChangesUpn) {
        if ($OldType -eq 'Federated' -or $NewType -eq 'Federated') {
            & $make 'Note' 'Federated sign-in' "This run changes email addresses only, so sign-in names stay as they are. One exception: if your sign-in service uses the email address as the login name (an alternate login ID on the mail attribute), people will sign in with the new address afterwards. Check that before a large run."
        }
        return
    }

    if ($NewType -eq 'Unknown') {
        if ($Directory -eq 'EXO') {
            & $make 'Warning' 'The new domain is not verified' "'$NewDomain' is not a verified domain in Microsoft 365, so sign-in names cannot move to it. Add and verify it in the Microsoft 365 admin center first."
        }
        else {
            & $make 'Warning' 'The new domain is not verified in Microsoft 365' "'$NewDomain' is not a verified domain in any Microsoft 365 tenant. If this forest syncs to Microsoft 365, the sync cannot use the new sign-in names: in the cloud each person becomes name@yourtenant.onmicrosoft.com and has to sign in to Microsoft 365 with that. Add and verify the domain in Microsoft 365 before you apply. If this forest does not sync to Microsoft 365, you can ignore this."
        }
    }
    elseif ($NewType -eq 'Federated') {
        if ($Directory -eq 'EXO') {
            & $make 'Warning' 'The new domain is federated' "'$NewDomain' sends sign-ins to your organisation's own sign-in service$service. Cloud-only accounts have no account there, so these people could not sign in after the change. Use a managed (not federated) domain for cloud-only accounts."
        }
        else {
            & $make 'Warning' 'The new domain is federated' "'$NewDomain' sends Microsoft 365 sign-ins to your organisation's own sign-in service$service. Before you apply, make sure that service accepts this domain and these accounts (with AD FS: the domain added with multiple-domain support). Otherwise people cannot sign in to Microsoft 365 after the next sync. Change one pilot account first and test its sign-in."
            if ($OldType -eq 'Federated') {
                & $make 'Note' 'Both domains are federated' "Moving a sign-in name straight from one federated domain to another does not always reach Microsoft 365. Check the pilot account in Microsoft 365 after the sync ('Compare with Microsoft 365' shows it) before you continue."
            }
        }
    }
    elseif ($NewType -eq 'Managed' -and $OldType -eq 'Federated') {
        & $make 'Warning' 'People move from federated to cloud sign-in' "'$OldDomain' signs in through your own sign-in service; '$NewDomain' signs in with a password held by Microsoft 365. Make sure password hash sync or pass-through authentication is turned on in Entra Connect, otherwise these people have no working password after the change. Change one pilot account first and test its sign-in."
    }
    elseif ($NewType -eq 'NotChecked') {
        & $make 'Note' 'Sign-in type not checked' "Could not ask Microsoft whether '$NewDomain' is a managed or a federated domain (this computer may have no internet access). If it is federated, or not yet verified in Microsoft 365, sort that out before you apply, and test one pilot account first."
    }
}

function Test-SmtpMigrationCloudSync {
    <#
    .SYNOPSIS
        True when Microsoft Entra Cloud Sync is in use: its service account (provAgentgMSA$) is in
        Active Directory, or its provisioning agent is installed on this computer. Read-only.
    #>
    [CmdletBinding()]
    param()
    if ($script:Fake) { return [bool]($script:Fake.ContainsKey('CloudSync') -and $script:Fake.CloudSync) }
    try {
        if (@(Get-Service -Name 'AADConnectProvisioningAgent' -ErrorAction SilentlyContinue).Count -gt 0) { return $true }
        if (@(Get-Service -DisplayName 'Microsoft Azure AD Connect Provisioning Agent' -ErrorAction SilentlyContinue).Count -gt 0) { return $true }
    }
    catch { }
    try {
        $hits = @(Invoke-MigLdapSearch -Filter '(&(objectClass=msDS-GroupManagedServiceAccount)(sAMAccountName=provAgentgMSA$))' -SizeLimit 5)
        return ($hits.Count -gt 0)
    }
    catch { return $false }
}
