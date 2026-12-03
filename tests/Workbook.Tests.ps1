#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
    Review workbook: reading the review tabs of an .xlsx file into lists per directory, and
    the sign-in name choice per row. Every workbook here is built by the test from made-up
    data (example.com); no real workbook is ever kept in the repository.
#>

BeforeAll {
    $root = Join-Path (Split-Path -Parent $PSScriptRoot) 'src\app'
    Get-Module SmtpMigration | Remove-Module -Force
    Import-Module (Join-Path $root 'SmtpMigration\SmtpMigration.psd1') -Force
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    function New-TestWorkbook {
        # Writes a small .xlsx. -Sheets is an ordered list of @{ Name; Rows }, a row being an
        # array of cell texts ($null leaves the cell out). Headings go in as shared strings,
        # Yes/No cells as inline strings and the rest as formula results, the three ways Excel
        # stores text. -StartRow leaves title rows above the data, as a real workbook has.
        param([string]$Path, [object[]]$Sheets)
        $shared = New-Object System.Collections.Generic.List[string]
        $esc = { param([string]$t) [System.Security.SecurityElement]::Escape($t) }
        $letters = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
        $parts = @{}
        $n = 0
        $sheetList = ''; $relList = ''
        foreach ($sheet in $Sheets) {
            $n++
            $xml = New-Object System.Text.StringBuilder
            [void]$xml.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>')
            $rowNumber = 0
            foreach ($row in $sheet.Rows) {
                $rowNumber++
                [void]$xml.Append("<row r=`"$rowNumber`">")
                $col = 0
                foreach ($cell in @($row)) {
                    $ref = "$($letters[$col])$rowNumber"
                    $col++
                    if ($null -eq $cell) { [void]$xml.Append("<c r=`"$ref`"/>"); continue }
                    $text = [string]$cell
                    if ($rowNumber -le 4) {
                        $shared.Add($text)
                        [void]$xml.Append("<c r=`"$ref`" t=`"s`"><v>$($shared.Count - 1)</v></c>")
                    }
                    elseif (@('Yes', 'No', 'N/A', 'Needs Review') -contains $text) {
                        [void]$xml.Append("<c r=`"$ref`" t=`"inlineStr`"><is><t>$(& $esc $text)</t></is></c>")
                    }
                    else {
                        [void]$xml.Append("<c r=`"$ref`" t=`"str`"><f>IF(A1=`"`",`"`",A1)</f><v>$(& $esc $text)</v></c>")
                    }
                }
                [void]$xml.Append('</row>')
            }
            [void]$xml.Append('</sheetData></worksheet>')
            $parts["xl/worksheets/sheet$n.xml"] = $xml.ToString()
            $sheetList += "<sheet name=`"$(& $esc $sheet.Name)`" sheetId=`"$n`" r:id=`"rId$n`"/>"
            $relList += "<Relationship Id=`"rId$n`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet`" Target=`"worksheets/sheet$n.xml`"/>"
        }
        $parts['xl/workbook.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' + $sheetList + '</sheets></workbook>'
        $parts['xl/_rels/workbook.xml.rels'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $relList + '</Relationships>'
        $sst = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        foreach ($s in $shared) { $sst += "<si><r><t>$(& $esc $s)</t></r><rPh><t>ignored</t></rPh></si>" }
        $parts['xl/sharedStrings.xml'] = $sst + '</sst>'

        if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
        $file = [System.IO.File]::Open($Path, [System.IO.FileMode]::CreateNew)
        try {
            $zip = New-Object System.IO.Compression.ZipArchive($file, [System.IO.Compression.ZipArchiveMode]::Create)
            try {
                foreach ($name in $parts.Keys) {
                    $entry = $zip.CreateEntry($name)
                    $writer = New-Object System.IO.StreamWriter($entry.Open(), (New-Object System.Text.UTF8Encoding($false)))
                    try { $writer.Write([string]$parts[$name]) } finally { $writer.Dispose() }
                }
            }
            finally { $zip.Dispose() }
        }
        finally { $file.Dispose() }
    }

    function New-ReviewWorkbook {
        param([string]$Path)
        $users = @(
            , @('Users Review')
            , @('Current domain: old.example.com | New domain: new.example.org')
            , @($null)
            , @('Email Domain Update', 'UPN Update', 'Client Notes', 'Display Name', 'Current Primary Email', 'Proposed Primary Email', 'Current UPN', 'Proposed UPN', 'Directory Source', 'Account Status')
            , @('Yes', 'Yes', $null, 'Ann Archer', 'ann@old.example.com', 'ann@new.example.org', 'ann@old.example.com', 'ann@new.example.org', 'Synced from AD', 'Active')
            , @('Yes', 'No', 'keeps sign-in', 'Bob Baker', 'bob@old.example.com', 'bob@new.example.org', 'bob@old.example.com', 'bob@new.example.org', 'Synced from AD', 'Active')
            , @('Yes', 'Yes', $null, 'Cara Cole', 'cara@old.example.com', 'cara@new.example.org', 'cara.j@old.example.com', 'cara.j@new.example.org', 'Cloud-only / not directory-synced', 'Active')
            , @('N/A', 'Yes', $null, 'Dan Dale', $null, $null, 'dan@old.example.com', 'dan@new.example.org', 'Synced from AD', 'Active')
            , @('Needs Review', 'Needs Review', $null, 'Eve Ellis', 'eve@old.example.com', 'eve@new.example.org', 'eve@old.example.com', 'eve@new.example.org', 'Synced from AD', 'Active')
            , @('No', 'No', 'left', 'Finn Ford', 'finn@old.example.com', 'finn@new.example.org', 'finn@old.example.com', 'finn@new.example.org', 'Synced from AD', 'Sign-in blocked')
            , @('N/A', 'N/A', $null, 'Guest & Co <outside>', 'guest@example.net', $null, 'guest_example.net#EXT#@tenant.onmicrosoft.com', $null, 'Cloud-only / not directory-synced', 'Active')
            , @('Yes', 'Needs Review', $null, 'Hal Hart', 'hal@old.example.com', 'hal@new.example.org', 'hal@old.example.com', 'hal@new.example.org', 'Synced from AD', 'Active')
        )
        $groups = @(
            , @('Groups Review')
            , @($null)
            , @($null)
            , @('Email Domain Update', 'UPN Update', 'Client Notes', 'Group Name', 'Group Type', 'Current Primary Email', 'Proposed Primary Email', 'Directory Source', 'Has Teams')
            , @('Yes', 'N/A', $null, 'Projects', 'Microsoft 365', 'projects@old.example.com', 'projects@new.example.org', 'Cloud-only / not directory-synced', 'Yes')
            , @('Yes', 'N/A', $null, 'Sales Team', 'Distribution list', 'sales@old.example.com', 'sales@new.example.org', 'Synced from AD', 'No')
            , @('N/A', 'N/A', $null, 'Admins', 'Security', $null, $null, 'Synced from AD', 'No')
        )
        $summary = @(@('Review Summary'), @('Users', '8'))
        New-TestWorkbook -Path $Path -Sheets @(
            @{ Name = 'Client Review'; Rows = @(, @('Read me first')) },
            @{ Name = 'Users Review'; Rows = $users },
            @{ Name = 'Groups Review'; Rows = $groups },
            @{ Name = 'Summary'; Rows = $summary }
        )
    }
}

Describe 'Reading a review workbook' {
    BeforeAll {
        $script:book = Join-Path $TestDrive 'Review.xlsx'
        New-ReviewWorkbook -Path $script:book
        $script:read = Get-SmtpMigrationReviewWorkbook -Path $script:book
    }

    It 'reads every row of the review tabs and nothing from the other tabs' {
        @($script:read.Rows).Count | Should -Be 11
        @($script:read.Rows | Where-Object { $_.Kind -eq 'Group' }).Count | Should -Be 3
        @($script:read.Rows | ForEach-Object { $_.Sheet } | Sort-Object -Unique) | Should -Be @('Groups Review', 'Users Review')
    }

    It 'reads shared, inline and formula text, with the row number of the sheet' {
        $ann = @($script:read.Rows | Where-Object { $_.Name -eq 'Ann Archer' })[0]
        $ann.EmailDecision | Should -Be 'Yes'
        $ann.CurrentEmail | Should -Be 'ann@old.example.com'
        $ann.NewUpn | Should -Be 'ann@new.example.org'
        $ann.Directory | Should -Be 'AD'
        $ann.Row | Should -Be 5
        @($script:read.Rows | Where-Object { $_.Name -eq 'Guest & Co <outside>' }).Count | Should -Be 1
    }

    It 'tells the decisions apart' {
        $by = @{}
        foreach ($r in $script:read.Rows) { $by[$r.Name] = $r }
        $by['Bob Baker'].UpnDecision | Should -Be 'No'
        $by['Dan Dale'].EmailDecision | Should -Be 'NA'
        $by['Eve Ellis'].EmailDecision | Should -Be 'Review'
        $by['Cara Cole'].Directory | Should -Be 'EXO'
        $by['Projects'].UpnDecision | Should -Be 'NA'
        $by['Projects'].GroupType | Should -Be 'Microsoft 365'
    }

    It 'works out the domains and that sign-in names keep their own first part' {
        $script:read.OldDomain | Should -Be 'old.example.com'
        $script:read.NewDomain | Should -Be 'new.example.org'
        $script:read.SuggestedUpnMode | Should -Be 'KeepUpnPrefix'
    }

    It 'says so when the file is not a workbook or has no review tab' {
        $junk = Join-Path $TestDrive 'junk.xlsx'
        'not a zip' | Set-Content -LiteralPath $junk
        { Get-SmtpMigrationReviewWorkbook -Path $junk } | Should -Throw '*could not be opened*'
        $plain = Join-Path $TestDrive 'plain.xlsx'
        New-TestWorkbook -Path $plain -Sheets @(@{ Name = 'Sheet1'; Rows = @(@('Name', 'Email'), @('A', 'a@old.example.com')) })
        { Get-SmtpMigrationReviewWorkbook -Path $plain } | Should -Throw '*No review tab*'
        { Get-SmtpMigrationReviewWorkbook -Path (Join-Path $TestDrive 'missing.xlsx') } | Should -Throw '*does not exist*'
    }
}

Describe 'Lists from a review workbook' {
    BeforeAll {
        $script:book = Join-Path $TestDrive 'Review.xlsx'
        New-ReviewWorkbook -Path $script:book
        $script:out = Join-Path $TestDrive 'out'
        $script:result = Import-SmtpMigrationReviewWorkbook -Path $script:book -OutputRoot $script:out
        $script:list = { param($Key) @($script:result.Lists | Where-Object { $_.Key -eq $Key })[0] }
    }

    It 'makes one list per directory and kind of change, with only the rows marked Yes' {
        @($script:result.Lists | ForEach-Object { $_.Key }) | Should -Be @('AD-Email', 'AD-SignInOnly', 'Cloud-Email')
        (& $script:list 'AD-Email').Count | Should -Be 4
        (& $script:list 'Cloud-Email').Count | Should -Be 2
        (& $script:list 'AD-SignInOnly').Count | Should -Be 1
        (& $script:list 'AD-SignInOnly').Change | Should -Be 'UpnOnly'
        (& $script:list 'AD-Email').Directory | Should -Be 'AD'
        (& $script:list 'Cloud-Email').Directory | Should -Be 'EXO'
    }

    It 'writes the sign-in choice of each person' {
        $rows = @(Import-Csv -LiteralPath (& $script:list 'AD-Email').File)
        $by = @{}
        foreach ($r in $rows) { $by[$r.Name] = $r }
        $by['Ann Archer'].UpdateUpn | Should -Be 'Yes'
        $by['Bob Baker'].UpdateUpn | Should -Be 'No'
        $by['Hal Hart'].UpdateUpn | Should -Be 'No'
        $by['Sales Team'].UpdateUpn | Should -Be ''
        $by['Ann Archer'].EmailAddress | Should -Be 'ann@old.example.com'
        $by['Ann Archer'].NewEmailAddress | Should -Be ''
        (& $script:list 'AD-Email').UpdateUpn | Should -BeTrue
        @(Import-Csv -LiteralPath (& $script:list 'AD-SignInOnly').File)[0].EmailAddress | Should -Be 'dan@old.example.com'
    }

    It 'lists what was not imported, with the reason, and counts the rest' {
        @($script:result.NotImported | ForEach-Object { $_.Name }) | Should -Be @('Eve Ellis', 'Hal Hart')
        $script:result.NotImported[0].Reason | Should -BeLike '*email address decision is still needed*'
        $script:result.NotImported[1].Reason | Should -BeLike '*sign-in name decision is still needed*'
        Test-Path -LiteralPath $script:result.NotImportedFile | Should -BeTrue
        $script:result.Counts.Rows | Should -Be 11
        $script:result.Counts.Yes | Should -Be 7
        $script:result.Counts.No | Should -Be 1
        $script:result.Counts.NotApplicable | Should -Be 2
        $script:result.OldDomain | Should -Be 'old.example.com'
        $script:result.UpnMode | Should -Be 'KeepUpnPrefix'
    }

    It 'gives every row with its decision, for reading without any connection' {
        $rows = @($script:result.Rows)
        $rows.Count | Should -Be 11
        @($rows | Where-Object { $_.Status -eq 'To look at' } | ForEach-Object { $_.Name }) | Should -Be @('Eve Ellis', 'Hal Hart')
        @($rows | Where-Object { $_.Status -eq 'To look at' })[0].Reason | Should -BeLike '*decision is still needed*'
        @($rows | Where-Object { $_.Status -eq 'Stays as it is' }).Count | Should -Be 1
        @($rows | Where-Object { $_.Status -eq 'Nothing to change' }).Count | Should -Be 2
        @($rows | Where-Object { $_.Status -eq 'Will change' }).Count | Should -Be (11 - 2 - 1 - 2)
        $ann = @($rows | Where-Object { $_.Name -eq 'Ann Archer' })[0]
        $ann.Status | Should -Be 'Will change'
        $ann.CurrentAddress | Should -BeLike '*@old.example.com'
        $ann.ChangedIn | Should -Match 'Active Directory|Microsoft 365'
        @($rows | Where-Object { $_.Status -ne 'Will change' -and ($_.NewAddress -or $_.ProposedUPN) -and $_.Status -ne 'To look at' }).Count | Should -Be 0
    }

    It 'leaves the workbook as it was and keeps its lists in a folder of their own' {
        Split-Path -Parent (& $script:list 'AD-Email').File | Should -Be $script:result.Folder
        Split-Path -Leaf $script:result.Folder | Should -BeLike 'Workbook-*'
        (Get-SmtpMigrationReviewWorkbook -Path $script:book).Rows.Count | Should -Be 11
    }

    It 'tells someone who gives the workbook as the CSV file what to do' {
        { Import-SmtpMigrationTargets -CsvPath $script:book } | Should -Throw '*Excel workbook*'
    }
}

Describe 'Sign-in name choice per row' {
    BeforeEach {
        $script:annGuid = '31111111-1111-1111-1111-111111111111'
        $script:bobGuid = '32222222-2222-2222-2222-222222222222'
        Connect-SmtpMigrationFakeDirectory -UpnSuffixes @('old.example.com', 'new.example.org') -Objects @(
            New-SmtpMigrationFakeObject -Type User -SamAccountName 'ann' -Name 'Ann Archer' -ObjectGUID $script:annGuid -UserPrincipalName 'ann@old.example.com' -Mail 'ann@old.example.com' -ProxyAddresses @('SMTP:ann@old.example.com')
            New-SmtpMigrationFakeObject -Type User -SamAccountName 'bob' -Name 'Bob Baker' -ObjectGUID $script:bobGuid -UserPrincipalName 'bob@old.example.com' -Mail 'bob@old.example.com' -ProxyAddresses @('SMTP:bob@old.example.com')
            New-SmtpMigrationFakeObject -Type Group -SamAccountName 'sales' -Name 'Sales Team' -Mail 'sales@old.example.com' -ProxyAddresses @('SMTP:sales@old.example.com')
        ) | Out-Null
        $script:csv = Join-Path $TestDrive 'list.csv'
        "EmailAddress,UpdateUpn,Name`r`nann@old.example.com,Yes,Ann Archer`r`nbob@old.example.com,No,Bob Baker`r`nsales@old.example.com,,Sales Team" | Set-Content -LiteralPath $script:csv
        $script:targets = @(Import-SmtpMigrationTargets -CsvPath $script:csv)
    }

    It 'keeps the sign-in name of a row marked No and says so' {
        $p = Invoke-SmtpMigrationPreflight -Targets $script:targets -OldDomain 'old.example.com' -NewDomain 'new.example.org' -UpdateUpn
        $p.Plan[0].Status | Should -Be 'READY'
        $p.Plan[0].ProposedUPN | Should -Be 'ann@new.example.org'
        $p.Plan[1].Status | Should -Be 'READY'
        $p.Plan[1].ProposedUPN | Should -Be ''
        $p.Plan[1].ProposedPrimarySMTP | Should -Be 'bob@new.example.org'
        $p.Plan[1].Reason | Should -BeLike '*sign-in name is kept*'
        $p.Plan[2].Status | Should -Be 'READY'
    }

    It 'changes the address of that row and leaves its sign-in name alone when applied' {
        $p = Invoke-SmtpMigrationPreflight -Targets $script:targets -OldDomain 'old.example.com' -NewDomain 'new.example.org' -UpdateUpn
        $r = @(Invoke-SmtpMigrationApply -Preflight $p -Confirmation 'APPLY')
        @($r | Where-Object { $_.Result -ne 'SUCCESS' }).Count | Should -Be 0
        $ann = @(Get-SmtpMigrationFakeObject -ObjectGUID $script:annGuid)[0]
        $bob = @(Get-SmtpMigrationFakeObject -ObjectGUID $script:bobGuid)[0]
        $ann.UserPrincipalName | Should -Be 'ann@new.example.org'
        $bob.UserPrincipalName | Should -Be 'bob@old.example.com'
        $bob.mail | Should -Be 'bob@new.example.org'
    }

    It 'never switches sign-in changes on for a row when the check has them off' {
        $p = Invoke-SmtpMigrationPreflight -Targets $script:targets -OldDomain 'old.example.com' -NewDomain 'new.example.org'
        @($p.Plan | Where-Object { $_.ProposedUPN }).Count | Should -Be 0
        $p.Plan[1].Reason | Should -Not -BeLike '*sign-in name is kept*'
    }

    It 'carries the choice into saved batches, so a batch checked later keeps it' {
        $p = Invoke-SmtpMigrationPreflight -Targets $script:targets -OldDomain 'old.example.com' -NewDomain 'new.example.org' -UpdateUpn
        $folder = Join-Path $TestDrive 'Batches'
        $files = @(Export-SmtpMigrationBatches -Preflight $p -BatchSize 10 -OutputFolder $folder)
        $rows = @(Import-Csv -LiteralPath $files[0])
        @($rows | Where-Object { $_.EmailAddress -eq 'bob@old.example.com' })[0].UpdateUpn | Should -Be 'No'
        @($rows | Where-Object { $_.EmailAddress -eq 'ann@old.example.com' })[0].UpdateUpn | Should -Be ''
        $again = Invoke-SmtpMigrationPreflight -Targets @(Import-SmtpMigrationTargets -CsvPath $files[0]) -OldDomain 'old.example.com' -NewDomain 'new.example.org' -UpdateUpn
        @($again.Plan | Where-Object { $_.CurrentPrimarySMTP -eq 'bob@old.example.com' })[0].ProposedUPN | Should -Be ''
        @($again.Plan | Where-Object { $_.CurrentPrimarySMTP -eq 'ann@old.example.com' })[0].ProposedUPN | Should -Be 'ann@new.example.org'
    }
}
