@{
    RootModule        = 'SmtpMigration.psm1'
    ModuleVersion     = '3.1.0'
    GUID              = '5d0a5a8e-7d1e-4e57-9a8a-2f3e6c1b9d42'
    Author            = 'SMTP Migration Utility'
    Description       = 'Moves AD user and group primary SMTP addresses to a new domain, keeping every existing address, with preflight, backup, verification and rollback.'
    PowerShellVersion = '3.0'
    FunctionsToExport = '*'
    CmdletsToExport   = @()
    VariablesToExport = @()
    AliasesToExport   = @()
}
