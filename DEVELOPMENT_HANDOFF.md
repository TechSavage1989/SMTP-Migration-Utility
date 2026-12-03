# Development handoff

Current state for whoever continues this app. Read [AGENTS.md](AGENTS.md) first.

## Current version

- `VERSION`: **1.1.13** (colour choice for the notice on outgoing mail: five named colours or a colour code, remembered as `BannerColor`; not run against a real tenant). Before it, 1.1.12, published with SHA-256 `2ee21d72...bf27fb0` (calendars and presets for the From and Until dates of the notice on outgoing mail; picking a day by click is not exercised by the window test, the presets' dates are). Before it, 1.1.11, published with SHA-256 `c328c66c...5bad4d` (one Notify window for the announcement, each person's notice or both, with no saving first; reports as PDF, Word and Excel written by `SmtpMigration.Export.ps1` with no Office, and an Open button that skips the save dialog; row lists, Batches and the group picker drawn as cards (`CardList`); themed scroll bars; every window on the shared frame and screenshotted by the window test. The main page's lists stay tables on purpose: they sort, multi-select and hold hundreds of rows. The PDF, Word and Excel files were opened in real viewers from the CI log, not in Microsoft Office itself. CI green at b220efd: 250 Pester tests and the window test with a screenshot of every window). Before it, 1.1.10 (review workbook import, sign-in choice per row, focus no longer moves the bar; see its pull request. `Use-WorkbookList` (the "Load this list" click) is not exercised by the window test; the window is drawn there from a made-up result, and reading a workbook is covered by `tests/Workbook.Tests.ps1` with workbooks the test builds. The owner's real workbook was read once in the cloud session to compare its layout and was never committed). 1.1.9 is published (SHA-256 `4535d4e3...3fc4`, pull request 16; CI green at 45132e4: 221 Pester tests and the window test, including the action bar on one line, the shared window frames and the "One button design" check). Next, asked 2026-12-03: a per-row sign-in name choice (`UpdateUpn` column) and reading the owner's review workbook (.xlsx: Users Review and Groups Review tabs with Email Domain Update / UPN Update / Directory Source columns) into lists per directory; test with made-up data only. 1.1.8 is published (pull request 15; CI green at 5dee0cd: 221 Pester tests and the window test, including the banner module against the demo stand-in, the report window, fixed dialog footers, sections adjustable before a check, Reset layout and the How to fix cards. The notice on outgoing mail has not run against a real tenant). 1.1.7 is published (pull request 14 (CI green at ff04c3a: 185 Pester tests and the window test). 1.1.6 is published (pull request 13). 1.1.5 is published (pull request 12, CI green at 1e0c280). 1.1.4 is published (pull request 11, CI green at bfcb2e8: 158 Pester tests, window test with real mouse clicks). 1.1.3 is published (pull request 10, CI green at 044adf5). 1.1.2 is published (SHA-256 `2e441413...2e3f`, release run 47118392571 at f6aadf8); 1.1.1 is published (SHA-256 `587d89a9...6a9a`). Published, all signed, 2026-12-03: [1.0.0](https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/v1.0.0), [1.0.1](https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/v1.0.1) and [1.1.0](https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/v1.1.0) (release run 47112695469 at 64c479c, asset SHA-256 `7f5ae49a...a6e6` matches the published digest).
- Repository: https://github.com/TechSavage1989/SMTP-Migration-Utility (public; source and releases in the same repository).
- Update feed: GitHub `releases/latest` of that repository, asset `SmtpMigrationUtility.exe` plus `SmtpMigrationUtility.exe.sha256`.
- The PowerShell module inside is `SmtpMigration` 3.1.0 (the earlier folder-based v3 tool, now embedded).

## Build and test

```powershell
# Windows, Go 1.20.14 and Python 3 on PATH
.\scripts\build.ps1 -Version 1.0.0 -OutputDir dist
go test ./src
Invoke-Pester .\tests                       # Pester 5.6.1, Windows PowerShell 5.1
.\src\app\SelfTest\Invoke-SelfTest.ps1
python scripts/check_layout.py; python scripts/check_layout.py --self-test
.\tests\Test-Package.ps1 -Exe dist\SmtpMigrationUtility.exe -Version 1.0.0 -NextExe dist-next\SmtpMigrationUtility.exe -NextVersion 1.0.1 -ScreenshotDir screenshots
```

`go test` and `check_layout.py` also run on Linux. Everything else needs Windows.

## Code map

| Path | What |
|---|---|
| `src/main.go` | Payload embed, unpack/verify/repair, argument parsing, version compare, PE check (platform-neutral, unit-tested) |
| `src/launcher_windows.go` | Modes, consoles, message boxes, starting PowerShell |
| `src/update_windows.go` | `--install-update` helper: verify, swap, health wait, restore |
| `src/app/Start-SmtpMigrationGui.ps1` | WPF window: theme, responsive layout, pages, pickers, update UI, smoke test and screenshots |
| `src/app/AppUpdates.ps1` | Update check/download jobs and pure helpers |
| `src/app/HelpGuide.ps1`, `src/app/GuiExtras.ps1` | Built-in guide text; the guide, How to fix, report builder, Microsoft 365 comparison, sync server detection and tick-box confirmations (dot-sourced by the window) |
| `src/app/SmtpMigration/SmtpMigration.Guidance.ps1` | Read-only: fix guidance per skip reason, candidate lookups, AD vs Exchange Online comparison, custom CSV/HTML reports, Entra Connect server detection |
| `src/app/SmtpMigration/` | The migration module (`Domains.ps1` = domain detection, OU/group listing, UPN suffix add/undo) |
| `scripts/build.ps1`, `scripts/build_resources.py` | Build; Windows version resource (.syso) without third-party tools |
| `tests/` | Pester tests and `Test-Package.ps1` (the built exe end to end) |

## Settings and data

- `%LOCALAPPDATA%\SmtpMigrationUtility\settings.json`: theme, automatic update checks, postponed version, update cache (ETag), remembered form fields.
- Same folder: `launcher.log`, `startup-error.log`, `app\<version>-<id>\` (unpacked scripts), `update\` (downloads, health markers), `rollback\` (one previous exe).
- Run output: `Documents\SMTP-Migration\`.

## Verification record

| What | Where / commit | Result |
|---|---|---|
| `go test ./src`, `go vet` (linux and windows), `gofmt` | Linux container, before the first push | Passed |
| `check_layout.py` and `--self-test` | Linux container, before the first push | Passed |
| PowerShell syntax of every script | Parser check in the container | Passed |
| Pester, self-test, build, `Test-Package.ps1` (real window, screenshots, update install and rollback) | Hosted CI `windows-latest` | See the first pull request's CI run |
| Signed release | `release.yml` | Passed 2026-12-03, run 47099911422 at ca1667f: tests skipped via fingerprint, signed via OIDC, `Test-Package.ps1 -Signed` passed, asset SHA-256 `ba3f1877...1b73` matches the published digest |
| Independent safety audit: fixes in the engine and `tests/SafetyAudit.Tests.ps1` (17 tests; 14 fail on `main` `ad2b272`) | Linux container, PowerShell 7.4.6 with Pester 5.7.1 (5.6.1 was not downloadable there) | Passed, together with the existing Pester tests and the 22 self-test checks. `Download verification.rejects a real Windows program` needs Windows and was not run. Windows PowerShell 5.1 is covered by the pull request's CI. See [docs/SAFETY_AUDIT.md](docs/SAFETY_AUDIT.md) |
| Signed release 1.0.1 | `release.yml` | Passed 2026-12-03, run 47105867893 at f15ecb6: signed via OIDC, asset SHA-256 `cf9e6398...a6ff` matches the published digest |
| 1.1.0 (guide, How to fix, Microsoft 365 comparison, report builder, sync server detection, tick-box confirmations): `tests/Guidance.Tests.ps1` and the new window checks | Hosted CI `windows-latest` | Passed 2026-12-03 at fb976a1 (pull request 7): 141 Pester tests, self-test, package test and every real-window check. Sending through Microsoft 365 and Outlook drafts are covered with simulated sending only; neither has run against a real tenant or a real Outlook |
| 1.1.1 (taskbar identity, compact update notice, handlers act on the clicked control) | Hosted CI `windows-latest` | Passed 2026-12-03 at c790c71 (pull request 8), including real events raised on the last domain chip, the Undo tick box and the last count filter. What the taskbar draws needs a look on a real desktop |
| 1.1.2 (window opens in front: `Show-WindowInFront` at first render, launcher passes on the foreground right) | Hosted CI `windows-latest` | The window test covers the app with another window and checks it is raised above it. Reported on a real six-monitor desktop: 1.1.1 opened behind other windows; needs the owner's confirmation on that desktop |
| 1.1.3 (tick-box apply, chip copy with a busy clipboard, HTML notice, date selector, theme buttons, window position, merged settings) | Hosted CI `windows-latest` | Passed 2026-12-03 at 044adf5 (pull request 10). The window test ticks the box and applies in the demo, clicks two chips in a row with a locked clipboard, and drives the notice window; `AppUpdates.Tests.ps1` covers window placement and merged settings; `Guidance.Tests.ps1` covers the HTML notice and multipart `.eml`. Not seen on a real desktop here: the HTML preview (Windows WebBrowser control), Outlook drafts with `HTMLBody`, and a real Microsoft 365 send |
| 1.1.4 (app-styled message and confirmation windows, past runs on the Undo page) | Hosted CI `windows-latest` | See pull request 11. The window test builds the confirmation window (rows, badge, backup path, buttons) and checks the run it just applied is listed on the Undo page; `Guidance.Tests.ps1` covers `Get-SmtpMigrationRunHistory` |
| 1.1.5 (Migrate page layout: aligned form, folding settings, resizable sections, fits 1280 x 768) | Hosted CI `windows-latest` at 1920 x 1080 (`Set-DisplayResolution`) | Pull request 12, CI green at 1e0c280 (164 Pester tests, window test passed; it also deletes throw-away past runs with and without the question). The window test opens the window at 1280 x 728 and checks, before a check, after a check and with the settings open, that no page scrollbar shows and that the Check button, list, action buttons and step 5 are not cut off; it also resizes steps 2 and 3 through the remembered size. `AppUpdates.Tests.ps1` covers the `Layout` setting |
| 1.1.6 (direct send: stay-open notice, keep awake, progress bar with time left, close refused with a reason; visible drag handles in five places, resizable names box with a large editor, Step 2 width cap, Reason column fills, Copy links beside the domains) | Hosted CI `windows-latest` | See the pull request. The window test checks the notice text, that closing is refused with a reason while sending, and that keep-awake switches on and off; `Guidance.Tests.ps1` covers `Format-SmtpMigrationTimeLeft` |
| 1.1.7 (pop-up calendar and logo in the user notice; `tests/NoticeLogo.Tests.ps1`; the window test opens the calendar and picks a day. Not tested with real Outlook or a real Microsoft 365 send: the inline logo there is by the documented method only) | Hosted CI `windows-latest` | See the pull request. |
| 1.1.7 (batches in the app: list beside the batch files, status from run folders, check a batch from the list, next pending, failures again, marks, delete file) | Hosted CI `windows-latest` | See the pull request. `tests/Batches.Tests.ps1` covers the files and statuses; the window test saves batches in the demo, builds the Batches window, checks a batch from it and confirms it is linked to its run. |

Never re-run a row above on unchanged files; add a row when something new is verified.

## Known limitations

- **Not yet tested on Windows Server 2012 / PowerShell 3.0.** CI runs Windows PowerShell 5.1. The code avoids PS 4+/5 syntax on AD paths, and Go is pinned to 1.20.14 so the launcher runs on 2012, but a real 2012 run is still owed.
- Not tested against a live Active Directory, Exchange Server or Exchange Online tenant in CI: tests use the module's built-in fake directory.
- Adding a UPN suffix needs Enterprise Admin (or delegated rights on `CN=Partitions`); the app checks `allowedAttributesEffective` first.
- Unsigned local builds still update, but the "same publisher" check only applies when the running copy is signed.

## Documentation and test exceptions

- **No browser test runner:** the app is WPF, not HTML. The shared standard's browser-test items for the update UI are covered by `--smoke-test` (real window, progress value 46, focus kept during progress, release notes with an `<img onerror>` line rendered as plain text) and the screenshots it captures, run by `tests/Test-Package.ps1`.
- No app logo exists, so the README uses a text header.
- No license file yet; the README has no License section until the owner chooses one.

## Task history and approvals

- 2026-12-03: owner asked for a single-file app in a new GitHub repository, signed with their Azure Artifact Signing like their other apps; approved a **public** repository with a README; asked for a modern responsive UI, a sample CSV, OU/group browsing, domain detection with adding a missing sign-in suffix, and the no-retest/fast-release rule for all projects.
- The repository was created empty from the owner's computer. `main` was bootstrapped with one commit (README and .gitignore) so the first pull request had a base; all other work goes through pull requests.
- 2026-12-03: owner approved merging and publishing signed 1.0.0 once all checks pass, and asked Claude to set up signing itself. Done in the built-in browser: federated credential `smtp-migration-utility-release` on `github-codesign`, environment `release` with the three `AZURE_*` secrets.
- The same no-retest rule was added to `docs/REPOSITORY_STANDARDS.md` here; the identical edit is still owed in the owner's other app repositories.
| 1.1.8 (general announcement: text, recipients list, Bcc drafts, direct send; old-address wording on the notice and the announcement) | Hosted CI `windows-latest` | See the pull request. `tests/Announcement.Tests.ps1` covers the wording, the address list, the drafts and the demo send; the window test opens both windows in announcement mode, changes the old-address choice (including the second calendar) and checks the user notice follows. Not tested with a real Microsoft 365 send or real Outlook. |
| 1.1.8 (modern look: app-wide tick box and option button styles, `Chip` and `Segment`, Build a report rebuilt with plain-word chips, live preview and fixed footer) | Hosted CI `windows-latest` | See the pull request. The window test builds the report window and checks the chips, preview and footer; `Guidance.Tests.ps1` covers the headings. Still to review one by one: user notice, send, batches, How to fix, comparison, OU and group pickers. |
| 1.1.9 (shared frame for every window, commands under the list as four menus, one button design, notice window in two columns) | Hosted CI `windows-latest` | CI green at 45132e4. The window test checks the bar stays on one line at 1280 wide, opens every menu, draws eight windows with the shared frame and fails on any button drawn as a bare text link. |
| 1.1.8 (notice on outgoing mail: one Exchange Online mail flow rule with backup, confirmation, re-check, verify, undo) | Hosted CI `windows-latest`, against the demo stand-in only | See the pull request. `tests/Banner.Tests.ps1` covers every refusal, the backup, update, removal and undo. **Not run against a real tenant**: the `*-TransportRule` calls follow Microsoft's documentation only. |

These approvals are history for this change set, not standing permission for future ones.

## Planned next (asked for by the owner on 2026-12-03)

- **1.1.7: batches in the app** (asked 2026-12-03): after saving batch files, pick a batch and run it from the app; show each batch's status (not run, checked, applied, partly failed, undone) with its date and its run on the Undo page; run the next pending batch; re-run only the failures; mark done or skipped; open or delete batch files; progress across all batches.
- **1.1.8 too: banner on outgoing mail** (the owner asked on 2026-12-03 for all pending changes in one release) (asked 2026-12-03): an Exchange Online mail flow rule that adds a notice to mail from migrated accounts to outside recipients, saying the address has changed. Create, update and remove with the full safety path (preview, backup or log, confirmation, verify, undo). Check the cmdlet parameters against Microsoft's documentation first.
- **1.2.0:** apply fixes from "How to fix" in the app: use a different address for a row (no CSV edit), remove the clashing address from the other object, delete a duplicate contact. Every one of these is a directory write and needs the full path: preview, backup, confirmation, re-check, verify, and an undo entry (a new rollback `Kind`).
