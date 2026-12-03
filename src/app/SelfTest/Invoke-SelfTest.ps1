# Built-in self-test: exercises the whole engine against the in-memory demo
# directory. Needs nothing installed (no Pester, no AD, no Exchange Online) and
# runs on PowerShell 3.0+. Used by the GUI's "Run self-test" button and by
# "Run Self-Test.cmd". Never touches a real directory.

function Invoke-SmtpMigrationSelfTest {
    param([scriptblock]$OnResult)

    $results = New-Object System.Collections.Generic.List[object]
    $outRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('SmtpMigration-SelfTest-' + [guid]::NewGuid().ToString('N'))

    $assert = {
        param([bool]$Condition, [string]$Message)
        if (-not $Condition) { throw $Message }
    }

    $test = {
        param([string]$Name, [scriptblock]$Body)
        $row = $null
        try {
            & $Body
            $row = [pscustomobject]@{ Test = $Name; Result = 'PASS'; Detail = '' }
        }
        catch {
            $row = [pscustomobject]@{ Test = $Name; Result = 'FAIL'; Detail = $_.Exception.Message }
        }
        $results.Add($row)
        if ($OnResult) { $null = & $OnResult $row }
    }

    $old = 'old.example.com'
    $new = 'new.example.gov'
    $demoTargets = { @(Import-SmtpMigrationTargets -Identity $SmtpMigrationDemoIdentifiers) }
    $find = { param($Plan, $Id) @($Plan | Where-Object { $_.InputIdentifier -eq $Id })[0] }

    & $test 'Domain names are cleaned up and checked' {
        & $assert ((ConvertTo-SmtpMigrationDomain '  @New.Example.GOV ') -eq 'new.example.gov') 'normalization failed'
        $threw = $false; try { ConvertTo-SmtpMigrationDomain 'not a domain' | Out-Null } catch { $threw = $true }
        & $assert $threw 'an invalid domain was accepted'
    }

    & $test 'New address list keeps every old address and sets one new primary' {
        $p = @('SMTP:john.smith@old.example.com', 'smtp:jsmith@old.example.com', 'X500:/o=x/cn=jsmith')
        $set = @(New-MigProxyAddressSet -ProxyAddresses $p -OldPrimary 'john.smith@old.example.com' -NewPrimary 'john.smith@new.example.gov' -OldDomain $old -NewDomain $new)
        & $assert ($set -ccontains 'SMTP:john.smith@new.example.gov') 'new primary missing'
        & $assert ($set -ccontains 'smtp:john.smith@old.example.com') 'old primary not kept as alias'
        & $assert ($set -ccontains 'smtp:jsmith@new.example.gov') 'matching new alias missing'
        & $assert ($set -ccontains 'X500:/o=x/cn=jsmith') 'X500 address lost'
        & $assert (@($set | Where-Object { $_ -cmatch '^SMTP:' }).Count -eq 1) 'more than one primary'
    }

    & $test 'Multiple old-domain aliases are handled one by one' {
        $p = @('SMTP:a@old.example.com', 'smtp:b@old.example.com', 'smtp:c@old.example.com')
        $n = @(Get-MigNewDomainAddresses -ProxyAddresses $p -OldDomain $old -NewDomain $new -NewPrimary 'a@new.example.gov')
        & $assert ($n.Count -eq 3) "expected 3 new addresses, got $($n.Count)"
        & $assert ($n[0] -is [string]) 'result is nested'
    }

    & $test 'LDAP filters are escaped' {
        $f = Get-MigLdapFilter -Kind Owner -Value 'a(b)*@x.com'
        & $assert ($f -eq '(|(proxyAddresses=smtp:a\28b\29\2a@x.com)(mail=a\28b\29\2a@x.com)(userPrincipalName=a\28b\29\2a@x.com))') "unexpected filter $f"
    }

    & $test 'AD preflight classifies every kind of account correctly' {
        Connect-SmtpMigrationDemo | Out-Null
        $p = Invoke-SmtpMigrationPreflight -Targets (& $demoTargets) -OldDomain $old -NewDomain $new
        $plan = @($p.Plan)
        & $assert ((& $find $plan 'jsmith').Status -eq 'READY') 'jsmith should be READY'
        & $assert ((& $find $plan 'jsmith').NewAliases -eq 'jsmith@new.example.gov') 'jsmith aliases wrong'
        & $assert ((& $find $plan 'alice.doe@old.example.com').Status -eq 'READY') 'alice should be READY'
        & $assert ((& $find $plan 'sales').ObjectType -eq 'Group') 'sales should be a group'
        & $assert ((& $find $plan 'bwalker').Reason -like '*already used*') 'bwalker conflict not detected'
        & $assert ((& $find $plan 'ckerr').Reason -like 'Already migrated*') 'ckerr should be already migrated'
        & $assert ((& $find $plan 'dprice').Reason -like '*exactly one primary*') 'dprice two-primary not detected'
        & $assert ((& $find $plan 'legacy').Reason -like '*does not use*') 'legacy wrong domain not detected'
        & $assert ((& $find $plan 'Jane Smith').Reason -like 'More than one*') 'ambiguous name not detected'
        & $assert ((& $find $plan 'nobody').Reason -like 'No matching*') 'missing account not reported'
        & $assert ((& $find $plan 'mjones').Status -eq 'READY') 'mjones should be READY while Exchange Online is not connected'
    }

    & $test 'With Exchange Online connected, AD preflight also catches cloud-only clashes' {
        Connect-SmtpMigrationDemo | Out-Null
        Connect-SmtpMigrationDemoCloud | Out-Null
        $p = Invoke-SmtpMigrationPreflight -Targets (& $demoTargets) -OldDomain $old -NewDomain $new
        $m = & $find @($p.Plan) 'mjones'
        & $assert ($m.Status -eq 'SKIP' -and $m.Reason -like '*cloud-only*') "mjones clash not detected: $($m.Reason)"
    }

    & $test 'Apply needs the exact word APPLY and changes nothing otherwise' {
        Connect-SmtpMigrationDemo | Out-Null
        $p = Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -Identity 'jsmith') -OldDomain $old -NewDomain $new
        $threw = $false; try { Invoke-SmtpMigrationApply -Preflight $p -Confirmation 'apply' | Out-Null } catch { $threw = $true }
        & $assert $threw 'lowercase apply was accepted'
        $guid = $p.Plan[0].ObjectGUID
        & $assert ((@(Get-SmtpMigrationFakeObject -ObjectGUID $guid)[0].mail) -eq 'john.smith@old.example.com') 'object changed without APPLY'
    }

    & $test 'Apply, verify, then roll back restores the exact original (AD)' {
        Connect-SmtpMigrationDemo | Out-Null
        $p = Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -Identity @('jsmith', 'sales')) -OldDomain $old -NewDomain $new
        $guid = $p.Plan[0].ObjectGUID
        $before = @(Get-SmtpMigrationFakeObject -ObjectGUID $guid)[0]
        $paths = Save-SmtpMigrationPreflight -Preflight $p -OutputFolder (Join-Path $outRoot 'ad')
        $r = @(Invoke-SmtpMigrationApply -Preflight $p -Confirmation 'APPLY')
        & $assert (@($r | Where-Object { $_.Result -eq 'SUCCESS' }).Count -eq 2) ("apply failed: " + (($r | ForEach-Object { $_.Error }) -join ' '))
        $after = @(Get-SmtpMigrationFakeObject -ObjectGUID $guid)[0]
        & $assert ($after.mail -eq 'john.smith@new.example.gov') 'mail not updated'
        & $assert ($after.UserPrincipalName -eq $before.UserPrincipalName) 'UPN changed although not requested'
        $rb = @(Get-SmtpMigrationRollbackPlan -BackupPath $paths.BackupJson)
        & $assert (@($rb | Where-Object { $_.Status -eq 'RESTORE' }).Count -eq 2) 'rollback preview wrong'
        $rr = @(Invoke-SmtpMigrationRollback -RollbackPlan $rb -Confirmation 'ROLLBACK')
        & $assert (@($rr | Where-Object { $_.Result -eq 'RESTORED' }).Count -eq 2) ("rollback failed: " + (($rr | ForEach-Object { $_.Error }) -join ' '))
        $restored = @(Get-SmtpMigrationFakeObject -ObjectGUID $guid)[0]
        & $assert ((@($restored.proxyAddresses) -join '|') -ceq (@($before.proxyAddresses) -join '|')) 'addresses not restored exactly'
        & $assert ($restored.mail -eq $before.mail) 'mail not restored'
    }

    & $test 'Optional UPN change (keep prefix) is applied and rolled back' {
        Connect-SmtpMigrationDemo | Out-Null
        $p = Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -Identity 'jsmith') -OldDomain $old -NewDomain $new -UpdateUpn -UpnMode KeepUpnPrefix
        & $assert ($p.Plan[0].ProposedUPN -eq 'jsmith@new.example.gov') "unexpected UPN $($p.Plan[0].ProposedUPN)"
        $paths = Save-SmtpMigrationPreflight -Preflight $p -OutputFolder (Join-Path $outRoot 'upn')
        $r = @(Invoke-SmtpMigrationApply -Preflight $p -Confirmation 'APPLY')
        & $assert ($r[0].Result -eq 'SUCCESS' -and $r[0].UPNResult -eq 'Updated') "UPN apply failed: $($r[0].Error)"
        $rr = @(Invoke-SmtpMigrationRollback -RollbackPlan @(Get-SmtpMigrationRollbackPlan -BackupPath $paths.BackupJson) -Confirmation 'ROLLBACK')
        & $assert ($rr[0].Result -eq 'RESTORED') "UPN rollback failed: $($rr[0].Error)"
        & $assert (@(Get-SmtpMigrationFakeObject -ObjectGUID $p.Plan[0].ObjectGUID)[0].UserPrincipalName -eq 'jsmith@corp.local') 'UPN not restored'
    }

    & $test 'Nothing is written if the account changed after preflight' {
        Connect-SmtpMigrationDemo | Out-Null
        $p = Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -Identity 'jsmith') -OldDomain $old -NewDomain $new
        Set-SmtpMigrationFakeObjectValue -ObjectGUID $p.Plan[0].ObjectGUID -Property proxyAddresses -Value @('SMTP:someone.else@old.example.com')
        $r = @(Invoke-SmtpMigrationApply -Preflight $p -Confirmation 'APPLY')
        & $assert ($r[0].Result -eq 'FAILED' -and $r[0].PartialChange -eq 'No') 'stale plan was applied'
    }

    & $test 'Pilot: excluded and Migrate=No rows are left alone' {
        Connect-SmtpMigrationDemo | Out-Null
        $rows = @([pscustomobject]@{ Username = 'jsmith'; Migrate = 'Yes' }, [pscustomobject]@{ Username = 'adoe'; Migrate = 'No' }, [pscustomobject]@{ GroupName = 'sales'; Migrate = '' })
        $p = Invoke-SmtpMigrationPreflight -Targets $rows -OldDomain $old -NewDomain $new
        & $assert ($p.Plan[1].Status -eq 'EXCLUDED') 'Migrate=No not honoured'
        $n = Limit-SmtpMigrationPlan -Preflight $p -First 1
        & $assert ($n -eq 1 -and $p.Plan[2].Status -eq 'EXCLUDED') 'pilot limit not applied'
        $r = @(Invoke-SmtpMigrationApply -Preflight $p -Confirmation 'APPLY')
        & $assert ($r.Count -eq 1 -and $r[0].SamAccountName -eq 'jsmith') 'excluded rows were processed'
    }

    & $test 'Exchange Online: cloud-only objects migrate, synced ones are skipped, rollback works' {
        Connect-SmtpMigrationDemo | Out-Null
        Connect-SmtpMigrationDemoCloud | Out-Null
        $targets = @(Import-SmtpMigrationTargets -Identity $SmtpMigrationDemoCloudIdentifiers)
        $p = Invoke-SmtpMigrationPreflight -Directory EXO -Targets $targets -OldDomain $old -NewDomain $new
        $plan = @($p.Plan)
        & $assert ((& $find $plan 'info@old.example.com').Status -eq 'READY') 'shared mailbox should be READY'
        & $assert ((& $find $plan 'projects').ObjectType -eq 'Group') 'M365 group should be a group'
        & $assert ((& $find $plan 'jsmith').Reason -like 'Synced from on-premises*') 'synced object not skipped'
        $paths = Save-SmtpMigrationPreflight -Preflight $p -OutputFolder (Join-Path $outRoot 'exo')
        $r = @(Invoke-SmtpMigrationApply -Preflight $p -Confirmation 'APPLY')
        & $assert (@($r | Where-Object { $_.Result -eq 'SUCCESS' }).Count -eq 3) ("cloud apply failed: " + (($r | ForEach-Object { $_.Error }) -join ' '))
        $info = @(Get-SmtpMigrationFakeObject | Where-Object { $_.sAMAccountName -eq 'info' })[0]
        & $assert ($info.proxyAddresses -ccontains 'SMTP:info@new.example.gov') 'cloud primary not set'
        & $assert (@($info.proxyAddresses | Where-Object { $_ -like 'SPO:*' }).Count -eq 1) 'SPO address lost'
        $rr = @(Invoke-SmtpMigrationRollback -RollbackPlan @(Get-SmtpMigrationRollbackPlan -BackupPath $paths.BackupJson) -Confirmation 'ROLLBACK')
        & $assert (@($rr | Where-Object { $_.Result -eq 'RESTORED' }).Count -eq 3) ("cloud rollback failed: " + (($rr | ForEach-Object { $_.Error }) -join ' '))
    }

    & $test 'Find all accounts on the old domain (AD and Exchange Online)' {
        Connect-SmtpMigrationDemo | Out-Null
        Connect-SmtpMigrationDemoCloud | Out-Null
        $ad = @(Find-SmtpMigrationCandidates -OldDomain $old -Directory AD)
        $exo = @(Find-SmtpMigrationCandidates -OldDomain $old -Directory EXO)
        & $assert ($ad.Count -ge 5) "expected at least 5 AD candidates, got $($ad.Count)"
        & $assert ($exo.Count -eq 3) "expected 3 cloud-only candidates, got $($exo.Count)"
    }

    & $test 'Batch files and user notice are written' {
        Connect-SmtpMigrationDemo | Out-Null
        $p = Invoke-SmtpMigrationPreflight -Targets (& $demoTargets) -OldDomain $old -NewDomain $new
        $files = @(Export-SmtpMigrationBatches -Preflight $p -BatchSize 2 -OutputFolder (Join-Path $outRoot 'batches'))
        & $assert ($files.Count -ge 2) 'batches not written'
        $again = @(Import-SmtpMigrationTargets -CsvPath $files[0])
        & $assert ($again.Count -eq 2) 'batch file cannot be read back as input'
        $notice = Export-SmtpMigrationUserNotice -Rows $p.Plan -OutputFolder (Join-Path $outRoot 'notice')
        & $assert ($notice.Count -ge 3 -and (Test-Path -LiteralPath $notice.Template)) 'user notice not written'
    }

    & $test 'New address can use the logon name instead of the current name' {
        Connect-SmtpMigrationDemo | Out-Null
        $p = Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -Identity 'adoe') -OldDomain $old -NewDomain $new -NewLocalPart Username
        & $assert ($p.Plan[0].ProposedPrimarySMTP -eq 'adoe@new.example.gov') "unexpected new address $($p.Plan[0].ProposedPrimarySMTP)"
        & $assert ($p.Plan[0].NewAliases -like '*alice.doe@new.example.gov*') 'old name not mirrored as a new-domain alias'
    }

    & $test 'Exchange address policy produces a warning on READY rows' {
        Connect-SmtpMigrationDemo | Out-Null
        $p = Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -Identity 'pat') -OldDomain $old -NewDomain $new
        & $assert ($p.Plan[0].Status -eq 'READY' -and $p.Plan[0].Reason -like '*address policy*') "policy note missing: $($p.Plan[0].Reason)"
    }

    & $test 'Hybrid: add routing address, then undo' {
        Connect-SmtpMigrationDemo | Out-Null
        $p = Invoke-SmtpMigrationPreflight -Change RoutingAddress -RoutingDomain 'tenant.mail.onmicrosoft.com' -Targets @(Import-SmtpMigrationTargets -Identity @('adoe', 'jsmith'))
        & $assert ($p.Plan[0].Status -eq 'READY' -and $p.Plan[0].NewAliases -eq 'adoe@tenant.mail.onmicrosoft.com') "adoe routing proposal wrong: $($p.Plan[0].Reason)"
        & $assert ($p.Plan[1].Status -eq 'SKIP' -and $p.Plan[1].Reason -like 'Already has*') 'existing routing address not detected'
        $paths = Save-SmtpMigrationPreflight -Preflight $p -OutputFolder (Join-Path $outRoot 'routing')
        $r = @(Invoke-SmtpMigrationApply -Preflight $p -Confirmation 'APPLY')
        & $assert ($r[0].Result -eq 'SUCCESS') "routing apply failed: $($r[0].Error)"
        $o = @(Get-SmtpMigrationFakeObject -ObjectGUID $p.Plan[0].ObjectGUID)[0]
        & $assert ($o.proxyAddresses -ccontains 'smtp:adoe@tenant.mail.onmicrosoft.com' -and $o.proxyAddresses -ccontains 'SMTP:alice.doe@old.example.com') 'routing address not added correctly'
        $rr = @(Invoke-SmtpMigrationRollback -RollbackPlan @(Get-SmtpMigrationRollbackPlan -BackupPath $paths.BackupJson) -Confirmation 'ROLLBACK')
        & $assert ($rr.Count -eq 1 -and $rr[0].Result -eq 'RESTORED') 'routing undo failed'
        & $assert (-not (@(Get-SmtpMigrationFakeObject -ObjectGUID $p.Plan[0].ObjectGUID)[0].proxyAddresses -icontains 'smtp:adoe@tenant.mail.onmicrosoft.com')) 'routing address not removed by undo'
    }

    & $test 'Hybrid: point mail to Microsoft 365 only for accounts without an on-prem mailbox' {
        Connect-SmtpMigrationDemo | Out-Null
        $p = Invoke-SmtpMigrationPreflight -Change TargetAddress -RoutingDomain 'tenant.mail.onmicrosoft.com' -Targets @(Import-SmtpMigrationTargets -Identity @('frontdesk@old.example.com', 'pat'))
        & $assert ($p.Plan[0].Status -eq 'READY' -and $p.Plan[0].ProposedTargetAddress -eq 'SMTP:frontdesk@tenant.mail.onmicrosoft.com') "frontdesk proposal wrong: $($p.Plan[0].Reason)"
        & $assert ($p.Plan[1].Status -eq 'SKIP' -and $p.Plan[1].Reason -like '*on-premises mailbox*') 'on-prem mailbox not protected'
        $paths = Save-SmtpMigrationPreflight -Preflight $p -OutputFolder (Join-Path $outRoot 'target')
        $r = @(Invoke-SmtpMigrationApply -Preflight $p -Confirmation 'APPLY')
        & $assert ($r[0].Result -eq 'SUCCESS' -and $r[0].TargetAddress -eq 'SMTP:frontdesk@tenant.mail.onmicrosoft.com') "targetAddress apply failed: $($r[0].Error)"
        $rr = @(Invoke-SmtpMigrationRollback -RollbackPlan @(Get-SmtpMigrationRollbackPlan -BackupPath $paths.BackupJson) -Confirmation 'ROLLBACK')
        & $assert ($rr[0].Result -eq 'RESTORED') "targetAddress undo failed: $($rr[0].Error)"
        $o = @(Get-SmtpMigrationFakeObject -ObjectGUID $p.Plan[0].ObjectGUID)[0]
        & $assert (-not $o.targetAddress -and @($o.proxyAddresses).Count -eq 1) 'targetAddress or routing address left after undo'
    }

    & $test 'Hybrid repair: remove a wrong Microsoft 365 targetAddress, then undo' {
        Connect-SmtpMigrationDemo | Out-Null
        $found = @(Find-SmtpMigrationCandidates -Change ClearTargetAddress)
        & $assert ($found.Count -eq 1 -and $found[0].EmailAddress -eq 'pat@old.example.com') "repair search wrong ($($found.Count))"
        $p = Invoke-SmtpMigrationPreflight -Change ClearTargetAddress -Targets @(Import-SmtpMigrationTargets -Identity @('pat', 'frontdesk@old.example.com'))
        & $assert ($p.Plan[0].Status -eq 'READY') "pat should be READY: $($p.Plan[0].Reason)"
        & $assert ($p.Plan[1].Status -eq 'SKIP') 'account without targetAddress should be skipped'
        $paths = Save-SmtpMigrationPreflight -Preflight $p -OutputFolder (Join-Path $outRoot 'clear')
        $r = @(Invoke-SmtpMigrationApply -Preflight $p -Confirmation 'APPLY')
        & $assert ($r[0].Result -eq 'SUCCESS' -and -not $r[0].TargetAddress) "clear failed: $($r[0].Error)"
        $rr = @(Invoke-SmtpMigrationRollback -RollbackPlan @(Get-SmtpMigrationRollbackPlan -BackupPath $paths.BackupJson) -Confirmation 'ROLLBACK')
        & $assert ($rr[0].Result -eq 'RESTORED') "clear undo failed: $($rr[0].Error)"
        & $assert (@(Get-SmtpMigrationFakeObject -ObjectGUID $p.Plan[0].ObjectGUID)[0].targetAddress -eq 'SMTP:pat@tenant.mail.onmicrosoft.com') 'targetAddress not restored'
    }

    & $test 'Reports: AD mail accounts and name lookup' {
        Connect-SmtpMigrationDemo | Out-Null
        $rep = Export-SmtpMigrationReport -Report AdMailAccounts -OldDomain $old -OutputRoot (Join-Path $outRoot 'reports')
        & $assert ($rep.Rows.Count -ge 10 -and (Test-Path -LiteralPath $rep.Files[0])) 'mail account report empty'
        $j = @($rep.Rows | Where-Object { $_.SamAccountName -eq 'jsmith' })[0]
        & $assert ($j.OldDomainUsedFor -like 'Main address*') "old-domain use not reported: $($j.OldDomainUsedFor)"
        $look = Export-SmtpMigrationReport -Report NameLookup -Identities @('Jane Smith', 'adoe', 'Nobody Here') -OutputRoot (Join-Path $outRoot 'reports')
        & $assert (@($look.Rows | Where-Object { $_.Input -eq 'Jane Smith' }).Count -eq 2) 'ambiguous name should list both matches'
        & $assert (@($look.Rows | Where-Object { $_.Input -eq 'Nobody Here' -and $_.Matches -eq 0 }).Count -eq 1) 'missing name not reported'
        $csv = @(Import-SmtpMigrationTargets -CsvPath ($look.Files | Where-Object { $_ -like '*Usernames-For-Input.csv' }))
        & $assert ($csv.Count -eq 1) 'lookup result cannot be used as input'
    }

    & $test 'Reports: Exchange Online mailboxes and sync status' {
        Connect-SmtpMigrationDemo | Out-Null
        Connect-SmtpMigrationDemoCloud | Out-Null
        $rep = Export-SmtpMigrationReport -Report Mailboxes -Source EXO -IncludeStatistics -OutputRoot (Join-Path $outRoot 'reports')
        & $assert ($rep.Rows.Count -eq 4) "expected 4 mailboxes, got $($rep.Rows.Count)"
        & $assert (@($rep.Rows | Where-Object { $_.SizeMB -eq 1536 }).Count -eq 4) 'mailbox size not parsed'
        $sync = Export-SmtpMigrationReport -Report SyncStatus -Identities @('jsmith', 'info@old.example.com', 'nobody@old.example.com') -OutputRoot (Join-Path $outRoot 'reports')
        & $assert (@($sync.Rows | Where-Object { $_.SyncedFromAD -eq 'Yes' }).Count -eq 1 -and @($sync.Rows | Where-Object { $_.Found -eq 'No' }).Count -eq 1) 'sync status wrong'
        $envRep = Export-SmtpMigrationReport -Report Environment -Source EXO -OldDomain $old -NewDomain $new -OutputRoot (Join-Path $outRoot 'reports')
        & $assert (@($envRep.Rows | Where-Object { $_.Check -eq 'New domain accepted' -and $_.Status -eq 'OK' }).Count -eq 1) 'accepted-domain check wrong'
    }

    & $test 'Mailbox conversion to shared: preview, APPLY, undo' {
        Connect-SmtpMigrationDemo | Out-Null
        Connect-SmtpMigrationDemoCloud | Out-Null
        $plan = @(Get-SmtpMigrationMailboxTypePlan -Identities @('contractor1', 'info', 'jsmith', 'nobody') -Source EXO -TargetType Shared)
        & $assert ($plan[0].Status -eq 'READY') "contractor1 should be READY: $($plan[0].Reason)"
        & $assert ($plan[1].Reason -like 'Already*') 'already-shared mailbox not detected'
        & $assert ($plan[2].Reason -like 'Synced*') 'synced mailbox not protected'
        & $assert ($plan[3].Status -eq 'SKIP') 'missing mailbox not skipped'
        $threw = $false; try { Invoke-SmtpMigrationMailboxTypeChange -Plan $plan -Confirmation 'yes' | Out-Null } catch { $threw = $true }
        & $assert $threw 'conversion ran without APPLY'
        $out = Invoke-SmtpMigrationMailboxTypeChange -Plan $plan -Confirmation 'APPLY' -OutputRoot (Join-Path $outRoot 'mbx')
        & $assert ($out.Results.Count -eq 1 -and $out.Results[0].Result -eq 'SUCCESS') "conversion failed: $($out.Results[0].Error)"
        $rb = @(Get-SmtpMigrationRollbackPlan -BackupPath $out.Paths.BackupJson)
        & $assert ($rb.Count -eq 1 -and $rb[0].Status -eq 'RESTORE') 'conversion undo preview wrong'
        $rr = @(Invoke-SmtpMigrationRollback -RollbackPlan $rb -Confirmation 'ROLLBACK')
        & $assert ($rr[0].Result -eq 'RESTORED') "conversion undo failed: $($rr[0].Error)"
        $c = @(Get-SmtpMigrationFakeObject | Where-Object { $_.sAMAccountName -eq 'contractor1' })[0]
        & $assert ($c.RecipientTypeDetails -eq 'UserMailbox') 'mailbox type not restored'
    }

    try { Remove-Item -LiteralPath $outRoot -Recurse -Force -ErrorAction SilentlyContinue } catch { }

    foreach ($r in $results) { $r }
}

# Run directly (for example from "Run Self-Test.cmd").
if ($MyInvocation.InvocationName -ne '.') {
    $root = Split-Path -Parent $PSScriptRoot
    Import-Module (Join-Path $root 'SmtpMigration\SmtpMigration.psd1') -Force
    . (Join-Path $root 'Samples\DemoDirectory.ps1')

    Write-Host ''
    Write-Host 'SMTP Migration Utility - self-test (demo data only, nothing real is touched)' -ForegroundColor Cyan
    Write-Host "PowerShell $($PSVersionTable.PSVersion)" -ForegroundColor Gray
    Write-Host ''
    $all = @(Invoke-SmtpMigrationSelfTest -OnResult {
            param($r)
            if ($r.Result -eq 'PASS') { Write-Host "  PASS  $($r.Test)" -ForegroundColor Green }
            else { Write-Host "  FAIL  $($r.Test): $($r.Detail)" -ForegroundColor Red }
        })
    $failed = @($all | Where-Object { $_.Result -ne 'PASS' }).Count
    Write-Host ''
    if ($failed -eq 0) { Write-Host "All $($all.Count) checks passed." -ForegroundColor Green }
    else { Write-Host "$failed of $($all.Count) checks FAILED." -ForegroundColor Red }
    exit $failed
}
