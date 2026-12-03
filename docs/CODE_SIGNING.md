# Code signing

Release builds are signed with **Azure Artifact Signing** (formerly Trusted Signing), the same account and certificate profile as the owner's other apps. `release.yml` refuses to publish anything unsigned.

| Setting | Value |
|---|---|
| Endpoint | `https://eus.codesigning.azure.net` |
| Signing account | `networktoolkit-signing` |
| Certificate profile | `jpaull-codesign` |
| Timestamp | `http://timestamp.acs.microsoft.com` (SHA-256) |
| Client | `sign` .NET tool `0.9.1-beta.26552.4` |

These names are not secrets. The workflow signs in with **OIDC** (`azure/login@v2`), so no password or certificate is stored in GitHub.

## What is signed

1. Every `*.ps1`, `*.psm1` and `*.psd1` under `src/app/`, **before** they are embedded, so the unpacked scripts also run where Group Policy enforces `AllSigned` or `RemoteSigned`.
2. `SmtpMigrationUtility.exe`.

Each signature is checked (`Valid` and timestamped) before the release continues, and `tests/Test-Package.ps1 -Signed` checks the signed exe.

## One-time setup for this repository (done 2026-12-03)

Every app reuses one Entra app registration, **`github-codesign`** (client ID `3650bf16-e9fc-4804-ba0f-622ad615af6e`, tenant `caa7b9bf-f955-466c-adce-80e34be5553b`), which already has the signer role on the signing account. A new repository needs only two things, and nothing new is created in Azure:

1. **A federated credential on `github-codesign`** (Azure portal → App registrations → All applications → github-codesign → Certificates & secrets → Federated credentials → Add credential):
   - Scenario **Other issuer** (not the GitHub template: it builds the old subject format).
   - Issuer `https://token.actions.githubusercontent.com`, type **Explicit subject identifier**.
   - Subject in GitHub's immutable-ID format: `repo:TechSavage1989@44094233/<RepoName>@<repo id>:environment:release`. Get the repo id with `gh api repos/TechSavage1989/<RepoName> --jq .id` (44094233 is the owner id). For this repo: `repo:TechSavage1989@44094233/SMTP-Migration-Utility@1481982125:environment:release`.
   - Name `<repo-name>-release` (here `smtp-migration-utility-release`), audience left as `api://AzureADTokenExchange`.
2. **A GitHub environment `release`** (repo → Settings → Environments → New environment) with three environment secrets: `AZURE_CLIENT_ID` (the client ID above), `AZURE_TENANT_ID` (the tenant above) and `AZURE_SUBSCRIPTION_ID` (`cee1d7bf-15ca-4a29-b53d-1d7bf99fc1f7`, the owner's only subscription). These are identifiers, not passwords.

The quickest route is the Claude desktop app's built-in browser, which is already signed in to the Azure portal and GitHub; the Azure CLI is not installed on the owner's PC. GitHub secrets can't be read back, so values come from the Azure portal, not from another repository.

To test without publishing: **Actions → Release → Run workflow** with **dry_run** ticked. It signs and checks the build and keeps it as a workflow artifact for 7 days.
