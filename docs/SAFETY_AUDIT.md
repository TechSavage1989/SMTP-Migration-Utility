# Independent safety audit (2026-12-03)

A second, independent read of `main` at `ad2b272` and of open pull request #5, looking only for ways the app could damage a directory or lose data. Fixes and tests are in the same pull request as this file.

**What this audit can and cannot promise.** Everything here was checked by reading the code and by running it against the built-in fake directory and mocked Exchange commands. No real Active Directory, Exchange server, Exchange Online tenant or Windows Server 2012 machine was available. The logic is sound and well guarded, but the parts that talk to real systems have never run against one. Only the pilot at the end of this file can close that gap.

## Checked and found correct

- **Address list building.** Every existing address is kept, the old primary becomes an alias, each old-domain alias gains a new-domain twin, and there is exactly one uppercase `SMTP:` entry with no duplicates. X500, SIP and other non-SMTP entries pass through untouched.
- **AD writes replace, never append.** `proxyAddresses` and `mail` are sent as one replace in one commit, built from a fresh read of the account taken moments before.
- **One domain controller.** Reads, writes, conflict checks and read-back all use the same server. Accounts are re-read by GUID, so a rename or move between the check and the change is harmless.
- **Conflict checks** look at `proxyAddresses`, `mail` and the sign-in name, and at cloud-only Exchange Online objects when connected. They run at the check and again just before each write.
- **Exchange Online.** Synced objects are refused. Only SMTP addresses are touched. Groups, Microsoft 365 groups, mail users and mailboxes each use their own command.
- **Typed confirmations** are case-sensitive and enforced in the engine, not only in the window.
- **Updater.** Only this app's own file is replaced, after a SHA-256, product name and version check, and the previous version is put back if the new one does not open.
- **PowerShell 3.0.** No PowerShell 4 or 5 syntax or commands on the Active Directory paths.

## Found and fixed in this pull request

Ranked by how bad the outcome would be. "Likelihood" is for a typical run.

| # | What could go wrong | Likelihood | Fix |
|---|---|---|---|
| 1 | **"Point mail to Microsoft 365" replaced a targetAddress that pointed outside the organization.** A mail user who forwards to an outside mailbox was marked READY with only a note. Applying it sends that person's mail to Microsoft 365, where they have no mailbox. | Low, but mail is lost until someone notices | Such accounts are now skipped. An empty targetAddress, or one already at `*.onmicrosoft.com`, still works as before. |
| 2 | **Undo could revert accounts the run never changed.** The backup holds every account the check looked at, including skipped and left-out ones. If one of those was later changed by someone else, Undo offered to put it back. | Medium when Undo is used days later | Undo now reads the run's `PostChange-Results.csv` and only restores accounts the run wrote to. Others show `NOT CHANGED BY RUN`. `-AllObjects` gives the old behaviour. |
| 3 | **Exchange Online: a failed read of the sign-in name was treated as "no sign-in name".** The run could then change the sign-in name with nothing saved in the backup, so Undo could not put it back. | Low (needs a timeout or throttle at the wrong moment) | The read error now makes that row `ERROR`, and the account is not touched. |
| 4 | **Undo was not exact for an AD account that had no sign-in name before.** The sign-in name the run added stayed. | Low to medium (accounts created by older tools often have none) | Undo clears it again and verifies it. |
| 5 | **Undo wrote without re-checking.** It used the preview's picture of the account, however old, and would also have written a backup file's address list even if that list was not readable as addresses. | Low | Undo re-reads each account just before writing and stops if it changed. An unreadable address list blocks that account. |
| 6 | **A sign-in name changed between the check and Apply was overwritten.** | Low | Apply now stops for that account with nothing written. |
| 7 | **Two rows given the same new address were both READY.** The second failed at Apply, safely, but the plan was misleading. | Low | The second row is skipped at the check with a clear reason. |
| 8 | **Converting one mailbox, or looking up one name, failed with "property 'Count' cannot be found".** Nothing was changed, but the tool was unusable for a single item. Same cause as the selection crash fixed in pull request #5. | High for that feature | Fixed in the window code. |
| 9 | **Smaller hardening.** A hidden Exchange "Are you sure?" prompt could hang the windowless app. An error in the progress display could stop a run half-way and lose the results list. Clearing an already-empty AD attribute could be rejected by a domain controller. | Low | Exchange changes pass `-Confirm:$false`, progress errors are ignored, and empty attributes are not cleared again. |

Tests: `tests/SafetyAudit.Tests.ps1`, 17 tests. Fourteen of them fail on `main` and all pass with the fixes.

## Still open (not code bugs, or too large for this change)

1. **Nothing has run against a real directory.** The LDAP write code and the Exchange Online commands (`Set-Mailbox -WindowsEmailAddress`, `-EmailAddresses @{Add=...}`, `-MicrosoftOnlineServicesID`) follow Microsoft's documented usage as the builder understood it. I could not re-confirm them against the current documentation from this environment. The pilot must cover one of each recipient type you plan to change.
2. **Exchange Online can report FAILED for a change that worked.** The app reads the mailbox back immediately, and Exchange Online sometimes returns the old value for a few seconds. If you see "Verification failed" in the cloud, check the mailbox again after a minute before undoing.
3. **Addresses and sign-in name are two separate writes in AD.** If the second fails, the account is half changed. The results say so (`PartialChange`), and Undo fixes it, but it is not automatic.
4. **Multi-domain forests.** The duplicate check only searches the connected domain unless a global catalog is set with `-ConflictServer` and `-ConflictSearchBase` (command line only).
5. **An on-premises email address policy can switch the primary address back** later. The plan warns per account. Update the policy to the new domain first.
6. **Undo removes addresses added after the backup**, including X500 entries Exchange adds after a mailbox move. The preview lists them. Read that column before typing ROLLBACK on an old backup.
7. **Windows Server 2012 / PowerShell 3.0 is still untested**, as the handoff already says.

## Pilot plan (lab, or about 5 real accounts)

Do this once before any real batch. Stop at the first surprise.

**Before you start**
- The new domain is verified in Microsoft 365 and, if sign-in names will change, is a UPN suffix in the forest.
- Pick five accounts: one ordinary user with a single address, one user with several aliases and an X500 entry, one shared mailbox, one distribution group, and one cloud-only mailbox if you will use the Exchange Online side.
- For each, save the current state yourself, independently of the app: `Get-ADUser <name> -Properties proxyAddresses,mail,userPrincipalName,targetAddress` (or the Attribute Editor tab), copied into a text file.
- Run the app's own self-test (Settings) on the machine you will use. On Server 2012, this is the first real test of PowerShell 3.0.

**Round 1: check only**
1. Connect, list the five accounts, run the check with sign-in changes off.
2. Compare each READY row with your text file: old primary correct, new primary as expected, every existing alias accounted for.
3. Open `PreChange-Backup.json` and confirm each account's addresses match your text file exactly.

**Round 2: one account**
4. Leave out all but the ordinary user. Type APPLY.
5. On a different domain controller, look at the account in Attribute Editor: one `SMTP:` entry on the new domain, the old address as `smtp:`, every earlier entry still present, `mail` equal to the new primary.
6. Run a delta sync. In Exchange Online, confirm the same addresses, send a message to the old address and to the new one from outside, and confirm both arrive and that a reply shows the new address.
7. Use Undo on that run. Confirm the account matches your text file exactly, sync, and confirm mail to the old address still arrives.

**Round 3: the rest**
8. Apply to all five, this time with sign-in changes on if you plan to use them. Repeat steps 5 and 6 for each type. For the user with a changed sign-in name, sign in to Outlook on the web with the new name and check Teams and OneDrive open.
9. For the cloud-only mailbox, if it shows "Verification failed", wait a minute and check it by hand before undoing (see item 2 above).
10. Leave the pilot accounts for a working day. Then confirm nothing has switched the primary address back (item 5 above).
11. Undo one more account at the end, to prove Undo still works after a day and a sync.

**Go ahead with real batches only if** every account matched at steps 5, 6 and 7, mail flowed both ways, and nothing reverted overnight. Start with a batch of 20 to 50, not everyone.
