#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
<#
    Reports as Excel, Word and PDF files written by the app itself (no Office). The files are
    checked from the inside: the workbook is read back, the document is parsed, and every
    object of the PDF is found where its table says it is.
#>

BeforeAll {
    $root = Join-Path (Split-Path -Parent $PSScriptRoot) 'src\app'
    Get-Module SmtpMigration | Remove-Module -Force
    Import-Module (Join-Path $root 'SmtpMigration\SmtpMigration.psd1') -Force
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    $script:rows = @(
        [pscustomobject]@{ Status = 'READY'; Name = 'Ann Archer'; CurrentPrimarySMTP = 'ann@old.example.com'; ProposedPrimarySMTP = 'ann@new.example.org'; Reason = '' }
        [pscustomobject]@{ Status = 'SKIP'; Name = 'Bob (Baker) & Co <x>'; CurrentPrimarySMTP = 'bob@old.example.com'; ProposedPrimarySMTP = ''; Reason = '=SUM(1,2) is not a formula here; back\slash' }
        [pscustomobject]@{ Status = 'ERROR'; Name = 'Zoe'; CurrentPrimarySMTP = 'zoe@old.example.com'; ProposedPrimarySMTP = ''; Reason = ('Lookup failed. ' * 30).Trim() }
    )
    $script:many = @(1..160 | ForEach-Object { [pscustomobject]@{ Status = 'READY'; Name = "User $_"; CurrentPrimarySMTP = "user$_@old.example.com"; ProposedPrimarySMTP = "user$_@new.example.org"; Reason = '' } })
    $script:labels = @{ Status = 'Status'; Name = 'Name'; CurrentPrimarySMTP = 'Current address'; ProposedPrimarySMTP = 'New address'; Reason = 'Reason' }

    function Read-ZipText {
        param([string]$Path, [string]$Entry)
        $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
        try {
            $e = $zip.GetEntry($Entry)
            if ($null -eq $e) { return $null }
            $reader = New-Object System.IO.StreamReader($e.Open(), [System.Text.Encoding]::UTF8)
            try { return $reader.ReadToEnd() } finally { $reader.Dispose() }
        }
        finally { $zip.Dispose() }
    }
    function Write-FileToLog {
        # Puts a made file into the test log, so it can be opened in a real viewer afterwards.
        param([string]$Path)
        $bytes = [System.IO.File]::ReadAllBytes($Path)
        $sha = [System.BitConverter]::ToString((New-Object System.Security.Cryptography.SHA256Managed).ComputeHash($bytes)).Replace('-', '').ToLowerInvariant()
        $b64 = [System.Convert]::ToBase64String($bytes)
        Write-Host "BEGIN-PNG $(Split-Path -Leaf $Path) $sha"
        for ($i = 0; $i -lt $b64.Length; $i += 2000) { Write-Host ("B64 " + $b64.Substring($i, [Math]::Min(2000, $b64.Length - $i))) }
        Write-Host 'END-PNG'
    }
}

Describe 'Excel workbook' {
    BeforeAll {
        $script:xlsx = Join-Path $TestDrive 'report.xlsx'
        $script:made = Export-SmtpMigrationCustomReport -Rows $script:rows -Path $script:xlsx -Format Xlsx -Labels $script:labels -Title 'Check: every account' -Organization 'Example Org'
        $script:sheets = InModuleScope SmtpMigration -Parameters @{ P = $script:xlsx } { param($P) @(Read-MigXlsxSheets -Path $P) }
        Write-FileToLog $script:xlsx
    }

    It 'has the table on the first sheet with plain-word headings' {
        $script:made.Rows | Should -Be 3
        $script:sheets[0].Name | Should -Be 'Report'
        $head = $script:sheets[0].Rows[0]
        $head[1] | Should -Be 'Status'
        $head[3] | Should -Be 'Current address'
        @($script:sheets[0].Rows).Count | Should -Be 4
    }

    It 'keeps every value as text, including one that looks like a formula' {
        $xml = Read-ZipText $script:xlsx 'xl/worksheets/sheet1.xml'
        $xml | Should -Not -Match '<f>'
        $bob = $script:sheets[0].Rows[2]
        $bob[2] | Should -Be 'Bob (Baker) & Co <x>'
        $bob[5] | Should -Be '=SUM(1,2) is not a formula here; back\slash'
    }

    It 'says what the report is on a second sheet' {
        $script:sheets[1].Name | Should -Be 'About'
        @($script:sheets[1].Rows | ForEach-Object { $_[2] }) | Should -Contain 'Check: every account'
        @($script:sheets[1].Rows | ForEach-Object { $_[2] }) | Should -Contain 'Example Org'
    }

    It 'has the parts Excel needs' {
        foreach ($part in @('[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/styles.xml', 'xl/worksheets/sheet2.xml')) {
            $text = Read-ZipText $script:xlsx $part
            $text | Should -Not -BeNullOrEmpty
            { [xml]$text } | Should -Not -Throw
        }
    }
}

Describe 'Word document' {
    BeforeAll {
        $script:docx = Join-Path $TestDrive 'report.docx'
        Export-SmtpMigrationCustomReport -Rows $script:rows -Path $script:docx -Format Docx -Labels $script:labels -Title 'Check: every account' -Organization 'Example Org' | Out-Null
        $script:doc = [xml](Read-ZipText $script:docx 'word/document.xml')
        Write-FileToLog $script:docx
    }

    It 'is a document with one table row per row, and a heading row' {
        $ns = New-Object System.Xml.XmlNamespaceManager($script:doc.NameTable)
        $ns.AddNamespace('w', 'http://schemas.openxmlformats.org/wordprocessingml/2006/main')
        $script:doc.SelectNodes('//w:tbl/w:tr', $ns).Count | Should -Be 4
        $script:doc.SelectNodes('//w:tbl/w:tr[1]/w:tc', $ns).Count | Should -Be 5
        $script:doc.SelectNodes('//w:tbl/w:tr[1]/w:trPr/w:tblHeader', $ns).Count | Should -Be 1
        $script:doc.SelectNodes('//w:tblGrid/w:gridCol', $ns).Count | Should -Be 5
    }

    It 'holds the title, the organization and every value as text' {
        $text = $script:doc.DocumentElement.InnerText
        $text | Should -Match 'Check: every account'
        $text | Should -Match 'Example Org'
        $text | Should -Match 'Bob \(Baker\) & Co <x>'
        $text | Should -Match 'New address'
    }

    It 'has the parts Word needs' {
        (Read-ZipText $script:docx '[Content_Types].xml') | Should -Match 'wordprocessingml.document.main'
        (Read-ZipText $script:docx '_rels/.rels') | Should -Match 'word/document.xml'
    }
}

Describe 'PDF' {
    BeforeAll {
        $script:pdf = Join-Path $TestDrive 'report.pdf'
        Export-SmtpMigrationCustomReport -Rows (@($script:rows) + @($script:many)) -Path $script:pdf -Format Pdf -Labels $script:labels -Title 'Check: every account (test)' -Organization 'Example Org' | Out-Null
        $script:bytes = [System.IO.File]::ReadAllBytes($script:pdf)
        $script:text = [System.Text.Encoding]::GetEncoding(1252).GetString($script:bytes)
        Write-FileToLog $script:pdf
    }

    It 'starts and ends as a PDF' {
        $script:text.StartsWith('%PDF-1.4') | Should -BeTrue
        $script:text.TrimEnd().EndsWith('%%EOF') | Should -BeTrue
    }

    It 'has a table of objects that points at every object' {
        $m = [regex]::Match($script:text, 'startxref\n(\d+)\n%%EOF')
        $m.Success | Should -BeTrue
        $at = [int]$m.Groups[1].Value
        $script:text.Substring($at, 4) | Should -Be 'xref'
        $entries = [regex]::Matches($script:text.Substring($at), '(\d{10}) 00000 n ')
        $entries.Count | Should -BeGreaterThan 8
        $n = 0
        foreach ($e in $entries) {
            $n++
            $script:text.Substring([int]$e.Groups[1].Value, ("$n 0 obj").Length) | Should -Be "$n 0 obj"
        }
        [regex]::Match($script:text, '/Size (\d+)').Groups[1].Value | Should -Be ([string]($entries.Count + 1))
    }

    It 'runs over several pages, each with its content' {
        $pages = [int][regex]::Match($script:text, '/Type /Pages /Kids \[[^\]]*\] /Count (\d+)').Groups[1].Value
        $pages | Should -BeGreaterThan 1
        [regex]::Matches($script:text, '/Type /Page /Parent').Count | Should -Be $pages
        $script:text | Should -Match "Page $pages of $pages"
    }

    It 'gives every stream its true length' {
        foreach ($s in [regex]::Matches($script:text, '<< /Length (\d+) >>\nstream\n')) {
            $start = $s.Index + $s.Length
            $script:text.Substring($start + [int]$s.Groups[1].Value, 10) | Should -Be "`nendstream"
        }
    }

    It 'escapes brackets and backslashes and holds the values' {
        $script:text | Should -Match 'Bob \\\(Baker\\\) & Co <x>'
        $script:text | Should -Match 'back\\\\slash'
        $script:text | Should -Match 'user160@old\.example\.com'
        $script:text | Should -Match 'Check: every account \\\(test\\\)'
    }

    It 'prints a character outside Western European as a question mark, not as broken bytes' {
        $path = Join-Path $TestDrive 'odd.pdf'
        Export-SmtpMigrationCustomReport -Rows @([pscustomobject]@{ Name = ('Na' + [char]0x4E2D + 'me'); Note = "two`r`nlines" }) -Path $path -Format Pdf | Out-Null
        $t = [System.Text.Encoding]::GetEncoding(1252).GetString([System.IO.File]::ReadAllBytes($path))
        $t | Should -Match '\(Na\?me\)'
        $t | Should -Match '\(two lines\)'
    }
}

Describe 'Wrapping text for the PDF' {
    It 'breaks at spaces and splits a word that is too long' {
        InModuleScope SmtpMigration {
            @(Split-MigPdfText -Text 'one two three' -Width 7) | Should -Be @('one two', 'three')
            @(Split-MigPdfText -Text 'abcdefghij' -Width 4) | Should -Be @('abcd', 'efgh', 'ij')
            @(Split-MigPdfText -Text '' -Width 5).Count | Should -Be 1
            ConvertTo-MigXlsxColumnName 1 | Should -Be 'A'
            ConvertTo-MigXlsxColumnName 27 | Should -Be 'AA'
            ConvertTo-MigXlsxColumnName 52 | Should -Be 'AZ'
        }
    }
}

Describe 'Other formats still work' {
    It 'writes the same rows as a web page and as CSV' {
        $html = Join-Path $TestDrive 'r.html'
        $csv = Join-Path $TestDrive 'r.csv'
        (Export-SmtpMigrationCustomReport -Rows $script:rows -Path $html -Format Html).Rows | Should -Be 3
        (Export-SmtpMigrationCustomReport -Rows $script:rows -Path $csv -Format Csv).Rows | Should -Be 3
        @(Import-Csv -LiteralPath $csv).Count | Should -Be 3
    }
}
