# Development handoff

Current state for whoever continues this app. Read [AGENTS.md](AGENTS.md) first.

## Current version

- `VERSION`: **1.2.2** (bridge for the move to the TechSavageWorks organization: the updater trusts both owners and follows the API redirect), released by merging pull request 23. The release before it was 1.2.1 (select-all tick box lined up with the rows; one light/dark toggle), and before that 1.2.0 (fixes in How to fix, pull request 22).
- Every release below is signed and was published 2026-12-03 (times UTC) with `SmtpMigrationUtility.exe` and `SmtpMigrationUtility.exe.sha256`; each release run checked the uploaded asset against its digest. There are no pre-releases.

| Version | Published | Pull request | Release run | Exe SHA-256 | What |
|---|---|---|---|---|---|
| [1.1.13](https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/v1.1.13) | 18:33 | 20 | 47174759260 at fac3bc3 | `00670df3...7204` | Colour choice for the notice on outgoing mail; View every row of a review workbook |
| [1.1.12](https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/v1.1.12) | 18:12 | 19 | 47170384734 at 6562b52 | `2ee21d72...7fb0` | Calendars and presets for the From and Until dates of the notice on outgoing mail |
| [1.1.11](https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/v1.1.11) | 17:36 | 18 | 47163980613 at 7b75c03 | `c328c66c...ad4d` | One Notify window; reports as PDF, Word and Excel; lists as cards; every window on the shared frame |
| [1.1.10](https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/v1.1.10) | 16:57 | 17 | 47156161784 at 7c80f2a | `1a3e03c7...5524` | Review workbook import; sign-in choice per row |
| [1.1.9](https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/v1.1.9) | 16:44 | 16 | 47153931325 at c166b77 | `4535d4e3...3fc4` | Shared window frame, menus under the list, one button design |
| [1.1.8](https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/v1.1.8) | 16:08 | 15 | 47146661258 at cec77b1 | `97827501...002e` | Announcement, notice on outgoing mail, kept settings, adjustable sections |
| [1.1.7](https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/v1.1.7) | 15:32 | 14 | 47139329050 at bff06ab | `de5e9ccb...9b2c` | Batches in the app; calendar and logo in the user notice |
| [1.1.6](https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/v1.1.6) | 15:06 | 13 | 47134191261 at 7072d72 | `c394ba02...df84` | Visible drag handles, bigger names box, send safeguards |
| [1.1.5](https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/v1.1.5) | 14:45 | 12 | 47129848977 at 83114e3 | `6da2137f...db5d` | Migrate page layout |
| [1.1.4](https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/v1.1.4) | 14:21 | 11 | 47125288537 at 45f57c4 | `909634a9...606d` | App-styled confirmation windows, past runs on the Undo page |
| [1.1.3](https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/v1.1.3) | 14:00 | 10 | 47121536622 at 008675b | `c8b3da92...72ed` | Tick-box apply and copy fixes, designed notice email |
| [1.1.2](https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/v1.1.2) | 13:43 | 9 | 47118392571 at f6aadf8 | `2e441413...2e3f` | Window opens in front |
| [1.1.1](https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/v1.1.1) | 13:23 | 8 | 47114844261 at 65fbc5f | `587d89a9...6a9a` | Taskbar icon |
| [1.1.0](https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/v1.1.0) | 13:10 | 7 | 47112695469 at 64c479c | `7f5ae49a...a6e6` | Guide, How to fix, reports, comparison, tick-box confirmations |
| [1.0.1](https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/v1.0.1) | 12:29 | 5 | 47105867893 at f15ecb6 | `cf9e6398...a6ff` | App icon, selection crash fix |
| [1.0.0](https://github.com/TechSavage1989/SMTP-Migration-Utility/releases/tag/v1.0.0) | 11:52 | 1 to 3 | 47099911422 at ca1667f (run by hand) | `ba3f1877...1b73` | First release |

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
| `src/app/SmtpMigration/SmtpMigration.Fixes.ps1` | 1.2.0 fixes from How to fix: checking and keeping an address chosen for a row (`AddressChoices` setting), removing an address from the object that holds it, deleting a duplicate contact, and their undo (rollback kinds `FixRemoveAddress`, `FixDeleteContact`) |
| `src/app/SmtpMigration/SmtpMigration.Guidance.ps1` | Read-only: fix guidance per skip reason, candidate lookups, AD vs Exchange Online comparison, custom CSV/HTML reports, Entra Connect server detection |
| `src/app/SmtpMigration/` | The migration module (`Domains.ps1` = domain detection, OU/group listing, UPN suffix add/undo) |
| `src/app/SmtpMigration/SmtpMigration.Banner.ps1`, `.Batches.ps1`, `.Notify.ps1`, `.Export.ps1`, `.Workbook.ps1` | Notice on outgoing mail (the only `*-TransportRule` caller); batch files and their status; sending notices and the announcement through Graph; Excel, Word and PDF writers; reading a review workbook. See AGENTS.md for the rules on each |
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
| 1.1.8 (general announcement: text, recipients list, Bcc drafts, direct send; old-address wording on the notice and the announcement) | Hosted CI `windows-latest` | See the pull request. `tests/Announcement.Tests.ps1` covers the wording, the address list, the drafts and the demo send; the window test opens both windows in announcement mode, changes the old-address choice (including the second calendar) and checks the user notice follows. Not tested with a real Microsoft 365 send or real Outlook. |
| 1.1.8 (notice on outgoing mail: one Exchange Online mail flow rule with backup, confirmation, re-check, verify, undo) | Hosted CI `windows-latest`, against the demo stand-in only | See the pull request. `tests/Banner.Tests.ps1` covers every refusal, the backup, update, removal and undo. **Not run against a real tenant**: the `*-TransportRule` calls follow Microsoft's documentation only. |
| 1.1.8 (modern look: app-wide tick box and option button styles, `Chip` and `Segment`, Build a report rebuilt with plain-word chips, live preview and fixed footer) | Hosted CI `windows-latest` | See the pull request. The window test builds the report window and checks the chips, preview and footer; `Guidance.Tests.ps1` covers the headings. Still to review one by one: user notice, send, batches, How to fix, comparison, OU and group pickers. |
| 1.1.9 (shared frame for every window, commands under the list as four menus, one button design, notice window in two columns) | Hosted CI `windows-latest` | CI green at 45132e4. The window test checks the bar stays on one line at 1280 wide, opens every menu, draws eight windows with the shared frame and fails on any button drawn as a bare text link. |
| 1.1.10 (review workbook import, `UpdateUpn` sign-in choice per row, focus keeps the layout) | Hosted CI `windows-latest` | Pull request 17, CI green at 6afe1a0. `tests/Workbook.Tests.ps1` reads workbooks the test builds from example.com data; the window test draws the import window from a made-up result. `Use-WorkbookList` (the "Load this list" click) is not exercised by the window test. The owner's real workbook was read once in a cloud session to compare its layout and was never committed. |
| 1.1.11 (one Notify window, reports as PDF, Word and Excel with no Office, Open button, lists as cards, themed scroll bars, every window screenshotted) | Hosted CI `windows-latest` | Pull request 18, CI green at b220efd: 250 Pester tests and the window test with a screenshot of every window. The PDF, Word and Excel files were opened in real viewers from the CI log, not in Microsoft Office itself. The screenshots in `docs/images` are from this run. |
| 1.1.12 (calendars and presets for the From and Until dates of the notice on outgoing mail) | Hosted CI `windows-latest` | Pull request 19, CI green at 48d513c. The presets' dates are checked; picking a day by click is not exercised by the window test. |
| 1.1.13 (notice colour: five named colours or a colour code, remembered as `BannerColor`; View every row of a review workbook) | Hosted CI `windows-latest` | Pull request 20, CI green at b741e3e (the first push, 475aa49, failed and was fixed in the same pull request). Not run against a real tenant. |
| 1.2.0 (How to fix: use a different address, remove the clashing address from the other object, delete a duplicate contact, each with backup, typed word, re-check, verify and undo) | Linux container, PowerShell 7 with a small Pester stand-in (Pester 5.6.1 was not downloadable there); then hosted CI `windows-latest` | `tests/Fixes.Tests.ps1` (39 tests) and the other module tests passed in the container, apart from Recycle Bin deletes that need Windows. The window test (in a fresh demo) clicks Check address twice with the real mouse, keeps a chosen address and checks again, deletes the duplicate contact with the wrong and then the right word, and undoes it. Hosted Windows CI was green at `7c8e7d0` (293 Pester tests, self-test, window test, package). Its first run found the fix buttons missing on "Show who has it" ("Argument types do not match", now in AGENTS.md Gotchas); the screenshots `how-to-fix-owner.png` and `fix-delete-contact.png` were looked at. **Not run against a real Active Directory or Exchange Online**: the contact delete and re-create follow Microsoft's documentation only. |
| 1.2.1 (select-all tick box in line with the row tick boxes; one theme toggle instead of the sun and moon buttons) | Hosted CI `windows-latest` | The window test measures the heading tick box's centre against the first rows' tick boxes (within half a pixel) and saves `select-column.png` (the list's left columns, enlarged); it clicks the theme toggle twice, checks the theme, the icon (sun in dark, moon in light), the tooltip and the saved setting, checks the old two buttons are gone, and saves `theme-toggle-light.png` and `theme-toggle-dark.png`. The screenshots were looked at. |
| 1.2.2 (org-move bridge: `Test-AppTrustedUrl`, `ConvertFrom-AppRelease`, the check job and the download job accept `TechSavage1989` and `TechSavageWorks`; the check job follows at most two redirects, each to `api.github.com/repos/<either owner>/SMTP-Migration-Utility/...` or `/repositories/<id>/releases/latest`) | Linux container, PowerShell 7.4 with a small Pester stand-in (Pester 5.6.1 was not downloadable there); then hosted CI `windows-latest` | `tests/AppUpdates.Tests.ps1`: every Trusted URLs and Release parsing test passed in the container, including the new old-owner, TechSavageWorks, `/repositories/<id>` and `evil`-owner cases and the jobs' own allowlists (read from each job's `$allowed`); the same new tests fail on 1.2.1's `AppUpdates.ps1`. Not yet seen: a real redirect after the move, which only happens once the repository is transferred. |

Never re-run a row above on unchanged files; add a row when something new is verified.

## Known limitations

- **Not yet tested on Windows Server 2012 / PowerShell 3.0.** CI runs Windows PowerShell 5.1. The code avoids PS 4+/5 syntax on AD paths, and Go is pinned to 1.20.14 so the launcher runs on 2012, but a real 2012 run is still owed.
- Not tested against a live Active Directory, Exchange Server or Exchange Online tenant in CI: tests use the module's built-in fake directory.
- Adding a UPN suffix needs Enterprise Admin (or delegated rights on `CN=Partitions`); the app checks `allowedAttributesEffective` first.
- Unsigned local builds still update, but the "same publisher" check only applies when the running copy is signed.

## Documentation and test exceptions

- **No browser test runner:** the app is WPF, not HTML. The shared standard's browser-test items for the update UI are covered by `--smoke-test` (real window, progress value 46, focus kept during progress, release notes with an `<img onerror>` line rendered as plain text) and the screenshots it captures, run by `tests/Test-Package.ps1`.
- The app icon's master is `src/app/Assets/app-icon.svg`; the README shows `docs/images/icon.png` (see AGENTS.md for regenerating both).
- No license file yet; the README has no License section until the owner chooses one.

## Task history and approvals

- 2026-12-03: owner asked for a single-file app in a new GitHub repository, signed with their Azure Artifact Signing like their other apps; approved a **public** repository with a README; asked for a modern responsive UI, a sample CSV, OU/group browsing, domain detection with adding a missing sign-in suffix, and the no-retest/fast-release rule for all projects.
- The repository was created empty from the owner's computer. `main` was bootstrapped with one commit (README and .gitignore) so the first pull request had a base; all other work goes through pull requests.
- 2026-12-03: owner approved merging and publishing signed 1.0.0 once all checks pass, and asked Claude to set up signing itself. Done in the built-in browser: federated credential `smtp-migration-utility-release` on `github-codesign`, environment `release` with the three `AZURE_*` secrets.
- The same no-retest rule was added to `docs/REPOSITORY_STANDARDS.md` here; the identical edit is still owed in the owner's other app repositories.

These approvals are history for this change set, not standing permission for future ones.

## Planned next

- Batches (1.1.7) and the notice on outgoing mail (1.1.8) were planned here and have shipped.
- Still owed from earlier releases: a run on a real Windows Server 2012 / PowerShell 3.0; a real Active Directory, Exchange Server and Exchange Online tenant (including the outgoing-mail rule, Graph sending and Outlook drafts); the owner's confirmation on their six-monitor desktop that the window opens in front (1.1.2); the no-retest rule edit in the owner's other repositories' `docs/REPOSITORY_STANDARDS.md`.
