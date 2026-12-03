# Sample in-memory directory used by -DemoMode in both front-ends.
# Nothing here touches Active Directory.
#
# Domains: old.example.com -> new.example.gov
# AD identifiers: jsmith, adoe, sales, bwalker, ckerr, dprice, legacy, 'Jane Smith', mjones, nobody,
#                 frontdesk (mailbox in Microsoft 365), pat (on-prem mailbox with a wrong targetAddress)
# Hybrid routing domain: tenant.mail.onmicrosoft.com
# Exchange Online identifiers: info, projects, contractor1, jsmith (synced, so skipped)

function Get-SmtpMigrationDemoObjects {
    @(
        # Straightforward user with one extra old-domain alias and an X500 proxy.
        New-SmtpMigrationFakeObject -Type User -SamAccountName 'jsmith' -Name 'John Smith' -UserPrincipalName 'jsmith@corp.local' -Mail 'john.smith@old.example.com' -ProxyAddresses @(
            'SMTP:john.smith@old.example.com',
            'smtp:jsmith@old.example.com',
            'smtp:jsmith@tenant.mail.onmicrosoft.com',
            'X500:/o=Org/ou=Exchange/cn=Recipients/cn=jsmith'
        )

        # User whose UPN prefix differs from the email local part.
        New-SmtpMigrationFakeObject -Type User -SamAccountName 'adoe' -Name 'Alice Doe' -UserPrincipalName 'adoe@old.example.com' -Mail 'alice.doe@old.example.com' -ProxyAddresses @(
            'SMTP:alice.doe@old.example.com'
        )

        # Mail-enabled group.
        New-SmtpMigrationFakeObject -Type Group -SamAccountName 'sales' -Name 'Sales Team' -Mail 'sales@old.example.com' -ProxyAddresses @(
            'SMTP:sales@old.example.com',
            'smtp:sales-team@old.example.com'
        )

        # Conflict: someone else already owns ben.walker@new.example.gov.
        New-SmtpMigrationFakeObject -Type User -SamAccountName 'bwalker' -Name 'Ben Walker' -UserPrincipalName 'bwalker@corp.local' -Mail 'ben.walker@old.example.com' -ProxyAddresses @(
            'SMTP:ben.walker@old.example.com'
        )
        New-SmtpMigrationFakeObject -Type Contact -SamAccountName 'contact-bw' -Name 'External Ben' -Mail 'ben.walker@new.example.gov' -ProxyAddresses @(
            'SMTP:ben.walker@new.example.gov'
        )

        # Already migrated.
        New-SmtpMigrationFakeObject -Type User -SamAccountName 'ckerr' -Name 'Chris Kerr' -UserPrincipalName 'ckerr@new.example.gov' -Mail 'chris.kerr@new.example.gov' -ProxyAddresses @(
            'SMTP:chris.kerr@new.example.gov',
            'smtp:chris.kerr@old.example.com'
        )

        # Broken data: two uppercase primaries.
        New-SmtpMigrationFakeObject -Type User -SamAccountName 'dprice' -Name 'Dana Price' -UserPrincipalName 'dprice@corp.local' -Mail 'dana@old.example.com' -ProxyAddresses @(
            'SMTP:dana@old.example.com',
            'SMTP:dprice@old.example.com'
        )

        # Primary on an unrelated domain.
        New-SmtpMigrationFakeObject -Type User -SamAccountName 'legacy' -Name 'Legacy Account' -UserPrincipalName 'legacy@corp.local' -Mail 'legacy@other.example.org' -ProxyAddresses @(
            'SMTP:legacy@other.example.org'
        )

        # Two users with the same display name (ambiguous by Name).
        New-SmtpMigrationFakeObject -Type User -SamAccountName 'jsmith2' -Name 'Jane Smith' -UserPrincipalName 'jsmith2@corp.local' -Mail 'jane.smith@old.example.com' -ProxyAddresses @('SMTP:jane.smith@old.example.com')
        New-SmtpMigrationFakeObject -Type User -SamAccountName 'jsmith3' -Name 'Jane Smith' -UserPrincipalName 'jsmith3@corp.local' -Mail 'jane.smith2@old.example.com' -ProxyAddresses @('SMTP:jane.smith2@old.example.com')

        # AD user whose new address is already taken by a CLOUD-ONLY mailbox
        # (only caught once Exchange Online is connected).
        New-SmtpMigrationFakeObject -Type User -SamAccountName 'mjones' -Name 'Mary Jones' -UserPrincipalName 'mjones@corp.local' -Mail 'mary.jones@old.example.com' -ProxyAddresses @('SMTP:mary.jones@old.example.com')

        # Hybrid: AD account whose mailbox lives in Microsoft 365 but has no targetAddress yet.
        New-SmtpMigrationFakeObject -Type User -SamAccountName 'frontdesk' -Name 'Front Desk' -UserPrincipalName 'frontdesk@corp.local' -Mail 'frontdesk@old.example.com' -MailNickname 'frontdesk' -ProxyAddresses @('SMTP:frontdesk@old.example.com')

        # Hybrid: on-premises mailbox wrongly pointed at Microsoft 365; Exchange address policy applies.
        New-SmtpMigrationFakeObject -Type User -SamAccountName 'pat' -Name 'Pat Onprem' -UserPrincipalName 'pat@corp.local' -Mail 'pat@old.example.com' -MailNickname 'pat' -HomeMDB 'CN=DB01,CN=Databases,CN=Exchange' -RecipientTypeDetails 'UserMailbox' -AddressPolicyEnabled -TargetAddress 'SMTP:pat@tenant.mail.onmicrosoft.com' -ProxyAddresses @('SMTP:pat@old.example.com')

        # ---------------- Exchange Online side ----------------
        # Synced copy of John Smith (must be changed in AD, not in the cloud).
        New-SmtpMigrationFakeObject -Directory EXO -Type User -SamAccountName 'jsmith' -Name 'John Smith' -UserPrincipalName 'jsmith@corp.local' -IsDirSynced -ProxyAddresses @('SMTP:john.smith@old.example.com', 'smtp:jsmith@old.example.com', 'smtp:jsmith@tenant.mail.onmicrosoft.com')

        # Cloud-only shared mailbox.
        New-SmtpMigrationFakeObject -Directory EXO -Type User -RecipientTypeDetails SharedMailbox -SamAccountName 'info' -Name 'Info Mailbox' -ProxyAddresses @('SMTP:info@old.example.com', 'smtp:info@tenant.onmicrosoft.com', 'SPO:SPO_00000000-0000-0000-0000-000000000000@SPO_00000000')

        # Cloud-only Microsoft 365 group.
        New-SmtpMigrationFakeObject -Directory EXO -Type Group -RecipientTypeDetails GroupMailbox -SamAccountName 'projects' -Name 'Projects Team' -ProxyAddresses @('SMTP:projects@old.example.com', 'smtp:projects@tenant.onmicrosoft.com')

        # Cloud-only licensed user.
        New-SmtpMigrationFakeObject -Directory EXO -Type User -RecipientTypeDetails UserMailbox -SamAccountName 'contractor1' -Name 'Cloud Contractor' -UserPrincipalName 'contractor1@tenant.onmicrosoft.com' -ProxyAddresses @('SMTP:contractor1@old.example.com', 'smtp:contractor1@tenant.onmicrosoft.com')

        # Cloud-only mailbox that already owns mary.jones@new.example.gov.
        New-SmtpMigrationFakeObject -Directory EXO -Type User -RecipientTypeDetails SharedMailbox -SamAccountName 'maryjshared' -Name 'Mary Jones (shared)' -ProxyAddresses @('SMTP:mary.jones@new.example.gov')
    )
}

function Connect-SmtpMigrationDemo {
    Connect-SmtpMigrationFakeDirectory -Objects (Get-SmtpMigrationDemoObjects) -UpnSuffixes @('corp.local', 'old.example.com', 'new.example.gov')
}

function Connect-SmtpMigrationDemoCloud {
    Connect-SmtpMigrationFakeCloud -AcceptedDomains @('old.example.com', 'new.example.gov', 'tenant.onmicrosoft.com', 'tenant.mail.onmicrosoft.com')
}

$SmtpMigrationDemoIdentifiers = @'
# Demo identifiers (one per line). Lines starting with # are ignored.
jsmith
alice.doe@old.example.com
sales
bwalker
ckerr
dprice
legacy
Jane Smith
mjones
nobody
frontdesk@old.example.com
pat
'@

$SmtpMigrationDemoCloudIdentifiers = @'
# Demo Exchange Online identifiers. Tip: "Find all on old domain" fills this for you.
info@old.example.com
projects
contractor1
jsmith
'@
