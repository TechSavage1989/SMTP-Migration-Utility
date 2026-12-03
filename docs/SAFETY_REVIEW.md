# Review of the original SMTP migration script

The overall design is sound: preflight first, a backup, a typed `APPLY`, a re-check right before each write and a read-back afterwards. The core address logic is correct too. It keeps non-SMTP proxies, demotes the old primary, pairs each old-domain alias with a new-domain alias and promotes the new primary once. The problems are in the plumbing around that logic. Several of them can make the safety checks pass when they shouldn't.

Everything below is fixed in the new `SmtpMigration` module, and the tests in `Tests\SmtpMigration.Tests.ps1` cover each fix.

**Important caveat:** none of this has been executed yet. The tests were written but not run (see "How this was checked").

## High: can hide a real problem or leave AD half-changed

### 1. Arrays come back nested when an object has two or more old-domain addresses (likely; the tests will confirm)
`Get-SmtpAddressesForDomain`, `Get-NewDomainSmtpAddresses` and `Build-Proxies` end with `return ,$array`. The callers then wrap the call in `@(...)`, as in `foreach ($x in @(Get-NewDomainSmtpAddresses ...))`. The unary comma sends the array down the pipeline as a single object, and `@()` then wraps that object again. The loop runs once, and `$x` is the whole array instead of one address.

With only one old-domain address this goes unnoticed. With two or more (for example `SMTP:john.smith@old` plus `smtp:jsmith@old`), the likely results are:
- `Get-NewDomainSmtpAddresses` calls `.Substring()` with an array argument, which throws during preflight and stops the whole run, or
- the duplicate check binds the array to a `[string]` parameter and searches for `"a@new b@new"`, so it finds nothing and **real conflicts are missed**, and
- verification looks for `"SMTP:a@new b@new"`, so the object is **written and then reported FAILED**.

The test "Original script regression" runs a verbatim copy of the original helper and prints what your PowerShell version actually does. The new module never uses `return ,` and is tested with multi-alias objects.

### 2. The duplicate-address check only looks at `proxyAddresses`
An object whose `mail` (or UPN) is `ben@new.example.gov` but whose `proxyAddresses` is empty isn't found by the check. Contacts and older mail-enabled users often look like that. Entra ID treats proxy addresses and UPNs as one uniqueness space, so the sync would hit a duplicate-attribute error. The new check searches `proxyAddresses`, `mail` and `userPrincipalName`.

It also searches only the domain of whichever DC answered. In a multi-domain forest, use `-ConflictServer gc.yourdomain:3268 -ConflictSearchBase "DC=root,DC=..."` so the check runs against a global catalog. The original script couldn't see **cloud-only** objects at all. The new version checks them as well whenever Exchange Online is connected.

### 3. Lookup errors are reported as "not found"
`Get-UniqueAdUserByProperty` and the other lookups use `-ErrorAction SilentlyContinue`. If a DC is unreachable, times out or denies access, the row is reported "No unique AD object was found" instead of showing the real error. Errors now appear as an `ERROR` row with the real message, and the rest of the batch continues.

### 4. Reads and writes can go to different domain controllers
No `-Server` is passed, so each cmdlet can pick its own DC. A `Set-ADUser` on DC1 followed by a verification `Get-ADUser` on DC2 can fail before replication catches up, even though the change succeeded. The conflict check can also read a DC that hasn't seen a recent change yet. Every call in a run is now pinned to one writable DC.

### 5. No way to undo, and the backup goes to %TEMP%
The backup CSV is the only record of the previous state, and Disk Cleanup and Storage Sense delete `%TEMP%`. Nothing can restore from it either. Output now goes to `Documents\SMTP-Migration\Run-<timestamp>\` (configurable), including a JSON backup and a console transcript. A **Rollback** mode previews the restore and then puts back `proxyAddresses`, `mail` and UPN exactly as they were.

### 6. A UPN failure after the address write leaves a half-changed object
The address write and the UPN write are separate. If the UPN write fails, the result says FAILED, but the addresses have already changed and the report doesn't say so. The UPN was also never verified. Results now include a `PartialChange` column, and the UPN is verified too.

## Medium: surprising behaviour

7. **The new UPN is built from the email local part, not the current UPN.** For example, `jsmith@corp.local` with email `john.smith@old.example.com` becomes `john.smith@new.example.gov`. That changes the user's sign-in name. This is still the default (`SmtpPrefix`), but you can now choose `KeepUpnPrefix` (giving `jsmith@new.example.gov`), and the proposed UPN appears in the plan before anything is applied.
8. **Duplicate rows for the same object.** The same person listed twice, or once by name and once by email, resolves to one object. The second row then fails during apply with "object changed after preflight". Duplicates are now caught by ObjectGUID during preflight.
9. **`EmailAddress` lookups only check the `mail` attribute.** An address that exists only as an alias wasn't found. The lookup now falls back to proxy addresses.
10. **Domain input isn't validated.** Typing `@new.example.gov` would have produced `user@@new.example.gov`. Domains are now trimmed, a leading `@` is removed, the value is lowercased and the format is checked.
11. **Objects are re-read by DN at apply time.** A rename or OU move between preflight and apply made the object look missing. Objects are now re-read by ObjectGUID.
12. **"Already on the new domain" was reported as "does not use the old domain".** That's correct but unclear, so it now says "Already migrated".

## Low: tidy-ups
- `$matches = ...` in `Get-ProxyConflict` and `Get-UpnConflict` reuses the name of PowerShell's automatic `$Matches` variable. It's harmless here, but renamed.
- `exit 1` inside helper functions closes the whole host when the script is dot-sourced or run in ISE. The engine now throws and the front-ends decide what to do.
- Reading the UPN property on a group under `Set-StrictMode` throws. The original avoided this with `if ($isGroup)` everywhere. The engine now uses one safe property reader.

## Checked and correct in the original
- The proxy list is built correctly (including de-duplication and keeping X500, SIP and other types).
- LDAP filter escaping and `'` escaping in `-Filter`.
- Ambiguous matches are detected and skipped.
- The re-check before writing and the post-write verification approach.
- `APPLY` is case-sensitive.

## Things to confirm in your environment (not script bugs)
- **On-prem Exchange servers or Email Address Policies.** If an Exchange server still manages these recipients and the email address policy is enabled for them, Exchange may rewrite the addresses. In that case, use `Set-RemoteMailbox` / `Set-DistributionGroup`, or confirm the policy is disabled for these objects (`msExchPoliciesExcluded`).
- **The new domain must be verified in the M365 tenant** before you sync. Otherwise Exchange Online drops the new addresses, and Entra replaces any UPN on that domain with an `onmicrosoft.com` one.
- **UPN changes on federated domains.** Moving a user between a federated and a managed domain has extra Entra requirements. Test with one account first.

## How this was checked
I read the original line by line. The fixes are covered by about 30 Pester tests that run against an in-memory directory, so no AD is needed, plus three tests that mock the real AD cmdlets to check filter text, DC pinning and `-Clear` handling. **PowerShell couldn't be run in my workspace, so nothing has been executed yet**, including the tests and the GUI. Run them as shown in the README.

## What changed in version 2 (your later requirements)
- **No command line.** Double-click `SMTP Migration Utility.cmd`. The console hides itself once the window opens, and comes back with the message if something fails.
- **Runs on any domain-joined PC.** AD access now goes through .NET's built-in directory classes (LDAP, signed and sealed) instead of the ActiveDirectory module, so RSAT isn't needed. You can choose a DC and use alternate credentials.
- **Server 2012.** All code targets Windows PowerShell 3.0.
- **Exchange Online.** Cloud-only mailboxes, shared mailboxes, mail users, distribution groups and Microsoft 365 groups go through the same steps: preflight, backup, APPLY, verify and rollback. Synced objects are skipped with a pointer to the AD step. The app checks for PowerShell 5.1 and .NET 4.7.2 and can install the Exchange Online module. It also supports GCC High and DoD sign-in.
- **Universal.** No built-in domains or client names. Accounts can be picked by OU or group membership, given a specific new address per person, or have only their sign-in name changed.
- **Pilot and batches.** Limit a run to the first N accounts, leave out selected rows, save batch files, and honour a `Migrate=No` column.
- **After the change.** A user-notice list and template, and a delta-sync button for the Entra Connect server.
- **Ideas from your other scripts.** The exact `user@suffix` lookup is available on the command line (`-UpnLookupSuffix`). Behaviours that weren't safe were left out on purpose: picking the first of several matches, rewriting old addresses instead of keeping them, and changing accounts without a preflight.

### Exchange Online caveat
The Exchange Online write path follows Microsoft's documented cmdlets. It adds aliases with `-EmailAddresses @{Add=...}`, then sets the primary with `Set-Mailbox -WindowsEmailAddress`, or `-PrimarySmtpAddress` for groups and mail users. It changes the UPN with `-MicrosoftOnlineServicesID`. I couldn't run it against a real tenant, so **pilot it on one cloud-only test mailbox first**. Every change is verified, and rollback is available.

## Version 3: tools folded in from earlier migration scripts

I went through the Office 365 / Exchange Online, Discovery, Exchange migration, Exchange on-prem discovery and Google sections of your notes and folded the email-migration pieces into the same app, with the same safeguards (preview first, backup, typed confirmation, verify after, undo).

### Added

| From your notes | Now in the app |
|---|---|
| Hybrid Exchange Online Domain Change Process; batch updates that use `sAMAccountName@newdomain` as the new address | **New address uses the logon name** option (Step 2). The default is still to keep the current name before the @. |
| Exchange migration Target Address Tool; Exchange Server SMTP Proxy tool (tenant routing proxy stamper) | **Hybrid mail routing** in Step 2: *Add the Microsoft 365 routing address*, and *Point mail to Microsoft 365 (set targetAddress)*. Accounts that still have an on-premises mailbox are refused, because pointing them at Microsoft 365 would send their mail away. |
| TargetAddress Repair Utility (On-Prem AD) | *Repair: remove a wrong Microsoft 365 targetAddress*, only for accounts that still have an on-premises mailbox and no mailbox move in progress. **Find accounts for this change** lists them. |
| Adding the new primary while on-prem Exchange is still running | A note on each READY row when an Exchange email address policy applies to the account, plus an address-policy check in the Environment report. Otherwise a policy that still uses the old domain can switch addresses back. |
| sAMAccountName discovery from full name (list / CSV); "alias" lookup | Report: **find logon names from people's names**. It shows every match, so duplicate names stand out, and saves `Usernames-For-Input.csv`, which you can load as the account list. |
| AD Mail User / AD Mail Group export utilities; Export mail-enabled groups (AD); On-prem AD-sync mailbox discovery; GCDS mailbox-users filter | Reports: **every mail-enabled AD account** (addresses, sign-in name, targetAddress, Exchange type, enabled, last logon, OU, and where the old domain is still used) and **members of mail-enabled AD groups**. |
| EXO and Exchange 2013-2019 Mailbox Inventory & Statistics; Mail Group export; Mailbox Delegation export; Comprehensive environment export; Exchange 2013 environment discovery; Mailbox Type report | Reports, run against **Exchange Online or an Exchange server**: mailboxes (type, forwarding, holds, archive, size, last logon), groups and members (including Microsoft 365 and dynamic groups), permissions (Full Access, Send As, Send on Behalf), and environment + readiness checks. The checks cover accepted domains, address policies, connectors, certificates, client-access URLs, transport rules and remote domains, and flag anything still tied to the old domain. |
| Exchange Online Directory Sync Status Tool | Report: **synced from AD or cloud-only**, for a list or for everyone, including whether each recipient has a routing address. |
| Exchange Server Shared Mailbox Converter | **Convert mailboxes to shared (or back to regular)**, in Exchange Online or on the Exchange server. A synced mailbox is converted on-premises with `Set-RemoteMailbox`, so both sides agree. It warns when a mailbox is over 50 GB, on hold or has an archive, and the change can be undone from the Undo tab. |
| EXO: Migration Batch in "NeedsApproval" | Report: **migration batches and mailbox moves**, plus **Approve skipped items** for moves stuck in NeedsApproval. This needs you to type APPROVE, because the skipped items are not copied and it cannot be undone. |

The on-premises Exchange connection uses remote PowerShell (`http://server/PowerShell/`, Kerberos), so nothing has to be installed on the computer running the tool. Its commands are loaded with an `OnPrem` prefix, so they never clash with Exchange Online's commands of the same name.

### Deliberately left out

- **Overwriting proxyAddresses with only the new addresses**, and **picking the first match when a name is ambiguous** (from the older batch scripts). Both lose data or change the wrong account.
- **Assigning addresses to accounts that have none** (the "AD User Email Domain Updater" mode with a blank old domain, and the SamAccountName,Email `mail`-only script). Setting `mail` on an account with no mailbox does not create one and can confuse Entra Connect. Mail-enable the account in Exchange instead. A SamAccountName,Email file still works for accounts that do have an address, as a mapping.
- **Import mail users from CSV with passwords** (`New-MailUser`). It keeps passwords in a plain CSV file.
- **Completing, stopping or removing migration batches.** These are one-click actions in the Exchange admin center, and the app's move report shows when a batch is ready.
- **Content search and purge (eDiscovery)**. It deletes mail across mailboxes and has nothing to do with a domain change.
- **Outlook profile PRF / GPO and new-profile scripts.** These are client-side deployment and depend on each site's GPO setup. Autodiscover handles a domain change for most clients.
- **License assignment (Graph)**, group membership bulk-add tools, OneDrive/SharePoint, the CAL estimator and the non-email sections. They are outside email migration.
- **Google Workspace / Gmail domain change.** Your notes have links to Google's admin help, not scripts, and Google does this in the Admin console (or with GAM). Nothing in the notes could be safely automated here.

### Still untested

As before, nothing has been run yet. The self-test now has 22 checks, covering the new routing changes, reports and mailbox conversion against the demo data. Exchange server reports and conversions can only be tested against a real server: try them first in a lab, or with one test mailbox.
