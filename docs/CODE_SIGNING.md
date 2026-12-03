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

## One-time setup for this repository

The workflow job uses the GitHub environment **`release`**, so its token subject is
`repo:TechSavage1989/SMTP-Migration-Utility:environment:release`.

1. In the Azure portal, open the app registration (Microsoft Entra ID → App registrations) already used to sign the other apps → **Certificates & secrets** → **Federated credentials** → **Add credential**.
2. Scenario **GitHub Actions deploying Azure resources**; Organization `TechSavage1989`; Repository `SMTP-Migration-Utility`; Entity type **Environment**; Environment name `release`. Save.
3. In GitHub, open the repository → **Settings** → **Environments** → **New environment** named `release` (optionally restrict it to the `main` branch).
4. In that environment (or as repository secrets) add `AZURE_CLIENT_ID`, `AZURE_TENANT_ID` and `AZURE_SUBSCRIPTION_ID`, with the same values the other apps use.

The app registration already has the **Artifact Signing Certificate Profile Signer** role on the signing account, so nothing else changes in Azure.

To test without publishing: **Actions → Release → Run workflow** with **dry_run** ticked. It signs and checks the build and keeps it as a workflow artifact for 7 days.
