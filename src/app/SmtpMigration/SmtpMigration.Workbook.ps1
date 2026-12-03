# =============================================================================
# Review workbook: reads a migration review workbook (.xlsx) and turns the rows
# marked Yes into the app's own lists, one per directory and kind of change.
# Files only: nothing here touches a directory. Excel is not needed.
#
# A review tab is any sheet with a heading row that holds "Email Domain Update"
# and "Current Primary Email". Users also have "UPN Update", "Current UPN" and
# "Proposed UPN"; groups have "Group Name". "Directory Source" says where the
# object is changed: "Synced..." is Active Directory, anything else is the cloud.
# =============================================================================

$script:WorkbookMaxEntryBytes = 64MB

function ConvertFrom-MigXlsxColumn {
    # "A" -> 1, "AB" -> 28. Takes a cell reference such as "AB12".
    param([string]$Reference)
    $n = 0
    foreach ($ch in $Reference.ToUpperInvariant().ToCharArray()) {
        if (-not [char]::IsLetter($ch)) { break }
        $n = ($n * 26) + ([int][char]$ch - 64)
    }
    return $n
}

function Read-MigXlsxEntry {
    # One XML part of the workbook as a document, or $null when it is not there.
    param($Zip, [string]$Name)
    $entry = $Zip.GetEntry($Name)
    if ($null -eq $entry) { return $null }
    if ($entry.Length -gt $script:WorkbookMaxEntryBytes) { throw "The workbook part '$Name' is too large to read." }
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver = $null
    $stream = $entry.Open()
    try {
        $reader = [System.Xml.XmlReader]::Create([System.IO.Stream]$stream, $settings)
        try {
            $doc = New-Object System.Xml.XmlDocument
            $doc.XmlResolver = $null
            $doc.Load($reader)
            return $doc
        }
        finally { $reader.Close() }
    }
    finally { $stream.Dispose() }
}

function Get-MigXlsxText {
    # The text of a shared string or an inline string: its own <t> and the <t> of each run,
    # leaving out phonetic guides.
    param($Node)
    $sb = New-Object System.Text.StringBuilder
    foreach ($child in $Node.ChildNodes) {
        if ($child.LocalName -eq 't') { [void]$sb.Append($child.InnerText) }
        elseif ($child.LocalName -eq 'r') {
            foreach ($t in $child.ChildNodes) { if ($t.LocalName -eq 't') { [void]$sb.Append($t.InnerText) } }
        }
    }
    return $sb.ToString()
}

function Read-MigXlsxSheets {
    <#
        Every sheet of an .xlsx file as rows of text. A row is a hashtable of column number
        (1 = A) to text, with 'Row' holding the row number. Formulas give the value Excel
        last worked out. Returns objects with Name and Rows.
    #>
    param([Parameter(Mandatory = $true)][string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "The workbook '$Path' does not exist." }
    try {
        Add-Type -AssemblyName System.IO.Compression -ErrorAction Stop
        Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop
    }
    catch { throw 'Reading a workbook needs .NET Framework 4.5 or later on this computer. Save the tab as CSV instead.' }

    $file = $null
    $zip = $null
    try {
        try {
            $file = [System.IO.File]::Open((Get-Item -LiteralPath $Path).FullName, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
            $zip = New-Object System.IO.Compression.ZipArchive($file, [System.IO.Compression.ZipArchiveMode]::Read)
        }
        catch { throw "'$(Split-Path -Leaf $Path)' could not be opened as an Excel workbook (.xlsx): $($_.Exception.Message)" }

        $book = Read-MigXlsxEntry -Zip $zip -Name 'xl/workbook.xml'
        $rels = Read-MigXlsxEntry -Zip $zip -Name 'xl/_rels/workbook.xml.rels'
        if ($null -eq $book -or $null -eq $rels) { throw "'$(Split-Path -Leaf $Path)' is not an Excel workbook (.xlsx). Old .xls files must be saved as .xlsx first." }

        $targets = @{}
        foreach ($r in $rels.DocumentElement.ChildNodes) {
            if ($r.LocalName -ne 'Relationship') { continue }
            $t = [string]$r.GetAttribute('Target')
            if ($t.StartsWith('/')) { $t = $t.TrimStart('/') } else { $t = 'xl/' + $t }
            $targets[[string]$r.GetAttribute('Id')] = $t
        }

        $shared = New-Object System.Collections.Generic.List[string]
        $sst = Read-MigXlsxEntry -Zip $zip -Name 'xl/sharedStrings.xml'
        if ($null -ne $sst) {
            foreach ($si in $sst.DocumentElement.ChildNodes) {
                if ($si.LocalName -eq 'si') { $shared.Add((Get-MigXlsxText -Node $si)) }
            }
        }

        foreach ($sheetsNode in $book.DocumentElement.ChildNodes) {
            if ($sheetsNode.LocalName -ne 'sheets') { continue }
            foreach ($s in $sheetsNode.ChildNodes) {
                if ($s.LocalName -ne 'sheet') { continue }
                $rid = ''
                foreach ($a in $s.Attributes) { if ($a.LocalName -eq 'id' -and $a.NamespaceURI) { $rid = [string]$a.Value } }
                if (-not $rid -or -not $targets.ContainsKey($rid)) { continue }
                $doc = Read-MigXlsxEntry -Zip $zip -Name $targets[$rid]
                if ($null -eq $doc) { continue }

                $rows = New-Object System.Collections.Generic.List[object]
                foreach ($data in $doc.DocumentElement.ChildNodes) {
                    if ($data.LocalName -ne 'sheetData') { continue }
                    $rowNumber = 0
                    foreach ($rowNode in $data.ChildNodes) {
                        if ($rowNode.LocalName -ne 'row') { continue }
                        $rowNumber++
                        $given = [string]$rowNode.GetAttribute('r')
                        if ($given -match '^\d+$') { $rowNumber = [int]$given }
                        $row = @{ Row = $rowNumber }
                        $column = 0
                        foreach ($c in $rowNode.ChildNodes) {
                            if ($c.LocalName -ne 'c') { continue }
                            $column++
                            $ref = [string]$c.GetAttribute('r')
                            if ($ref) { $column = ConvertFrom-MigXlsxColumn -Reference $ref }
                            $type = [string]$c.GetAttribute('t')
                            $text = ''
                            foreach ($v in $c.ChildNodes) {
                                if ($v.LocalName -eq 'v') {
                                    $text = [string]$v.InnerText
                                    if ($type -eq 's') {
                                        $i = 0
                                        if ([int]::TryParse($text, [ref]$i) -and $i -ge 0 -and $i -lt $shared.Count) { $text = $shared[$i] } else { $text = '' }
                                    }
                                    elseif ($type -eq 'b') { $text = $(if ($text -eq '1') { 'TRUE' } else { 'FALSE' }) }
                                }
                                elseif ($v.LocalName -eq 'is') { $text = Get-MigXlsxText -Node $v }
                            }
                            if ($text -ne '') { $row[$column] = $text }
                        }
                        if ($row.Count -gt 1) { $rows.Add($row) }
                    }
                }
                [pscustomobject]@{ Name = [string]$s.GetAttribute('name'); Rows = $rows.ToArray() }
            }
        }
    }
    finally {
        if ($null -ne $zip) { $zip.Dispose() }
        if ($null -ne $file) { $file.Dispose() }
    }
}

function Get-MigWorkbookDecision {
    # Yes, No, NA (not applicable) or Review (anything else, including an empty cell).
    param([string]$Text)
    $t = ([string]$Text).Trim().ToLowerInvariant()
    if ($t -eq 'yes' -or $t -eq 'y' -or $t -eq 'true') { return 'Yes' }
    if ($t -eq 'no' -or $t -eq 'n' -or $t -eq 'false') { return 'No' }
    if ($t -eq 'n/a' -or $t -eq 'na' -or $t -eq 'not applicable') { return 'NA' }
    return 'Review'
}

function Get-SmtpMigrationReviewWorkbook {
    <#
    .SYNOPSIS
        Reads the review tabs of a migration review workbook (.xlsx). Nothing is changed or written.
    .OUTPUTS
        An object with Path, OldDomain, NewDomain, SuggestedUpnMode and Rows. Each row has Kind
        (User or Group), Name, GroupType, Directory (AD or EXO), EmailDecision and UpnDecision
        (Yes, No, NA, Review), CurrentEmail, NewEmail, CurrentUpn, NewUpn, Sheet and Row.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)

    $rows = New-Object System.Collections.Generic.List[object]
    $tabs = 0
    foreach ($sheet in @(Read-MigXlsxSheets -Path $Path)) {
        $map = $null
        $start = 0
        $all = @($sheet.Rows)
        for ($i = 0; $i -lt $all.Count -and $i -lt 25; $i++) {
            $found = @{}
            foreach ($k in @($all[$i].Keys)) {
                if ($k -is [string]) { continue }
                $found[([string]$all[$i][$k]).Trim().ToLowerInvariant()] = $k
            }
            if ($found.ContainsKey('email domain update') -and $found.ContainsKey('current primary email')) { $map = $found; $start = $i + 1; break }
        }
        if ($null -eq $map) { continue }
        $tabs++
        $isGroupTab = $map.ContainsKey('group name')
        $cell = {
            param($Row, [string]$Heading)
            if ($map.ContainsKey($Heading) -and $Row.ContainsKey($map[$Heading])) { return ([string]$Row[$map[$Heading]]).Trim() }
            return ''
        }
        for ($i = $start; $i -lt $all.Count; $i++) {
            $r = $all[$i]
            $name = & $cell $r $(if ($isGroupTab) { 'group name' } else { 'display name' })
            $currentEmail = & $cell $r 'current primary email'
            $currentUpn = & $cell $r 'current upn'
            if (-not $name -and -not $currentEmail -and -not $currentUpn) { continue }
            $source = & $cell $r 'directory source'
            $rows.Add([pscustomobject]@{
                    Kind          = $(if ($isGroupTab) { 'Group' } else { 'User' })
                    Name          = $name
                    GroupType     = & $cell $r 'group type'
                    Directory     = $(if ($source -like 'Synced*') { 'AD' } else { 'EXO' })
                    EmailDecision = Get-MigWorkbookDecision (& $cell $r 'email domain update')
                    UpnDecision   = $(if ($isGroupTab) { 'NA' } else { Get-MigWorkbookDecision (& $cell $r 'upn update') })
                    CurrentEmail  = $currentEmail
                    NewEmail      = & $cell $r 'proposed primary email'
                    CurrentUpn    = $currentUpn
                    NewUpn        = & $cell $r 'proposed upn'
                    Sheet         = [string]$sheet.Name
                    Row           = [int]$r['Row']
                })
        }
    }
    if ($tabs -eq 0) {
        throw "No review tab was found in '$(Split-Path -Leaf $Path)'. A review tab has a heading row with 'Email Domain Update' and 'Current Primary Email'."
    }

    # The domains most rows move between, and whether sign-in names keep their own first part.
    $pairs = @{}
    $keepPrefix = $false
    foreach ($r in $rows) {
        $from = $null; $to = $null
        if ($r.EmailDecision -eq 'Yes') { $from = Split-MigAddress -Address $r.CurrentEmail; $to = Split-MigAddress -Address $r.NewEmail }
        elseif ($r.UpnDecision -eq 'Yes') { $from = Split-MigAddress -Address $r.CurrentUpn; $to = Split-MigAddress -Address $r.NewUpn }
        if ($null -ne $from -and $null -ne $to) {
            $key = ($from.Domain + '|' + $to.Domain).ToLowerInvariant()
            if ($pairs.ContainsKey($key)) { $pairs[$key]++ } else { $pairs[$key] = 1 }
        }
        if ($r.EmailDecision -eq 'Yes' -and $r.UpnDecision -eq 'Yes') {
            $mail = Split-MigAddress -Address $(if ($r.NewEmail) { $r.NewEmail } else { $r.CurrentEmail })
            $upn = Split-MigAddress -Address $r.NewUpn
            if ($null -ne $mail -and $null -ne $upn -and $mail.Local -ine $upn.Local) { $keepPrefix = $true }
        }
    }
    $old = ''; $new = ''
    $best = @($pairs.GetEnumerator() | Sort-Object -Property Value -Descending | Select-Object -First 1)
    if ($best.Count -eq 1) { $bits = ([string]$best[0].Key).Split('|'); $old = $bits[0]; $new = $bits[1] }

    return [pscustomobject]@{
        Path             = (Get-Item -LiteralPath $Path).FullName
        OldDomain        = $old
        NewDomain        = $new
        SuggestedUpnMode = $(if ($keepPrefix) { 'KeepUpnPrefix' } else { 'SmtpPrefix' })
        Rows             = $rows.ToArray()
    }
}

function Import-SmtpMigrationReviewWorkbook {
    <#
    .SYNOPSIS
        Turns the rows marked Yes in a review workbook into lists the app can check, one file
        per directory and kind of change, in a new folder. Nothing in a directory is changed.
    .DESCRIPTION
        Email lists hold EmailAddress (the current address), NewEmailAddress (only when the first
        part of the address changes), UpdateUpn (Yes or No per person) and Name.
        Sign-in-only lists hold people who keep their email address and get a new sign-in name.
        Rows that still need a decision, or are marked Yes without an address, go to
        Workbook-NotImported.csv with the reason.
    .OUTPUTS
        An object with Folder, OldDomain, NewDomain, UpnMode, Lists (Key, Label, Directory, Change,
        UpdateUpn, Count, File), NotImported (rows with a Reason), NotImportedFile, Counts and
        Rows: every row of the workbook with what was decided for it (Will change, Stays as it
        is, Nothing to change or To look at), for reading without a connection to any directory.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [string]$OutputRoot
    )

    $book = Get-SmtpMigrationReviewWorkbook -Path $Path
    $email = @{ AD = (New-Object System.Collections.Generic.List[object]); EXO = (New-Object System.Collections.Generic.List[object]) }
    $signIn = @{ AD = (New-Object System.Collections.Generic.List[object]); EXO = (New-Object System.Collections.Generic.List[object]) }
    $anyUpn = @{ AD = $false; EXO = $false }
    $held = New-Object System.Collections.Generic.List[object]
    $counts = @{ Rows = 0; Yes = 0; No = 0; NotApplicable = 0; NotImported = 0 }
    $heldWhy = @{}; $changed = @{}
    $hold = {
        param($Row, [string]$Reason)
        $heldWhy["$($Row.Sheet)|$($Row.Row)"] = $Reason
        $held.Add([pscustomobject]@{ Sheet = $Row.Sheet; Row = $Row.Row; Name = $Row.Name; Type = $Row.Kind; CurrentEmail = $Row.CurrentEmail; CurrentSignInName = $Row.CurrentUpn; Reason = $Reason })
    }

    foreach ($r in @($book.Rows)) {
        $counts.Rows++
        $dir = [string]$r.Directory
        if ($r.EmailDecision -eq 'Review') { & $hold $r 'The email address decision is still needed (not Yes, No or N/A).'; continue }

        if ($r.EmailDecision -eq 'Yes') {
            if (-not (Split-MigAddress -Address $r.CurrentEmail)) { & $hold $r 'Marked Yes, but the row has no current email address.'; continue }
            $upnChoice = ''
            if ($r.Kind -eq 'User') {
                $upnChoice = 'No'
                if ($r.UpnDecision -eq 'Yes' -and $r.NewUpn) { $upnChoice = 'Yes'; $anyUpn[$dir] = $true }
                elseif ($r.UpnDecision -eq 'Review') { & $hold $r 'The email address is imported, but the sign-in name decision is still needed. The sign-in name is left as it is.' }
            }
            $newAddress = ''
            $from = Split-MigAddress -Address $r.CurrentEmail
            $to = Split-MigAddress -Address $r.NewEmail
            if ($null -ne $to -and $to.Local -ine $from.Local) { $newAddress = $r.NewEmail }
            $changed["$($r.Sheet)|$($r.Row)"] = $true
            $email[$dir].Add([pscustomobject]@{ EmailAddress = $r.CurrentEmail; NewEmailAddress = $newAddress; UpdateUpn = $upnChoice; Name = $r.Name; Type = $(if ($r.Kind -eq 'Group') { $r.GroupType } else { 'User' }) })
            $counts.Yes++
            continue
        }

        if ($r.UpnDecision -eq 'Yes') {
            if (-not (Split-MigAddress -Address $r.CurrentUpn)) { & $hold $r 'Sign-in name marked Yes, but the row has no current sign-in name.'; continue }
            $changed["$($r.Sheet)|$($r.Row)"] = $true
            $signIn[$dir].Add([pscustomobject]@{ EmailAddress = $r.CurrentUpn; Name = $r.Name; Type = 'User' })
            $counts.Yes++
            continue
        }
        if ($r.UpnDecision -eq 'Review') { & $hold $r 'The sign-in name decision is still needed (not Yes, No or N/A).'; continue }
        if ($r.EmailDecision -eq 'No' -or $r.UpnDecision -eq 'No') { $counts.No++ } else { $counts.NotApplicable++ }
    }
    $counts.NotImported = $held.Count

    # Every row with its decision in plain words, to read through (no directory is asked).
    $review = New-Object System.Collections.Generic.List[object]
    foreach ($r in @($book.Rows)) {
        $key = "$($r.Sheet)|$($r.Row)"
        $status = 'Nothing to change'
        if ($heldWhy.ContainsKey($key)) { $status = 'To look at' }
        elseif ($changed.ContainsKey($key)) { $status = 'Will change' }
        elseif ($r.EmailDecision -eq 'No' -or $r.UpnDecision -eq 'No') { $status = 'Stays as it is' }
        $review.Add((New-Object PSObject -Property ([ordered]@{
                        Status         = $status
                        Name           = [string]$r.Name
                        Type           = $(if ($r.Kind -eq 'Group' -and $r.GroupType) { [string]$r.GroupType } else { [string]$r.Kind })
                        ChangedIn      = $(if ([string]$r.Directory -eq 'AD') { 'Active Directory' } else { 'Microsoft 365 (cloud-only)' })
                        CurrentAddress = [string]$r.CurrentEmail
                        NewAddress     = $(if ($r.EmailDecision -eq 'Yes') { [string]$r.NewEmail } else { '' })
                        CurrentUPN     = [string]$r.CurrentUpn
                        ProposedUPN    = $(if ($r.UpnDecision -eq 'Yes') { [string]$r.NewUpn } else { '' })
                        Reason         = $(if ($heldWhy.ContainsKey($key)) { [string]$heldWhy[$key] } else { '' })
                        Sheet          = [string]$r.Sheet
                        Row            = [string]$r.Row
                    })))
    }

    $folder = New-SmtpMigrationOutputFolder -Root $OutputRoot -Label 'Workbook'
    $lists = New-Object System.Collections.Generic.List[object]
    foreach ($dir in @('AD', 'EXO')) {
        $where = $(if ($dir -eq 'AD') { 'Active Directory' } else { 'Microsoft 365 (cloud-only)' })
        $tag = $(if ($dir -eq 'AD') { 'AD' } else { 'Cloud' })
        if ($email[$dir].Count -gt 0) {
            $file = Join-Path $folder "Workbook-$tag-Email.csv"
            Write-MigCsv -Rows $email[$dir].ToArray() -Path $file
            $lists.Add([pscustomobject]@{ Key = "$tag-Email"; Label = "Email addresses, changed in $where"; Directory = $dir; Change = 'Smtp'; UpdateUpn = [bool]$anyUpn[$dir]; Count = $email[$dir].Count; File = $file })
        }
        if ($signIn[$dir].Count -gt 0) {
            $file = Join-Path $folder "Workbook-$tag-SignInOnly.csv"
            Write-MigCsv -Rows $signIn[$dir].ToArray() -Path $file
            $lists.Add([pscustomobject]@{ Key = "$tag-SignInOnly"; Label = "Sign-in names only, changed in $where"; Directory = $dir; Change = 'UpnOnly'; UpdateUpn = $false; Count = $signIn[$dir].Count; File = $file })
        }
    }
    $heldFile = ''
    if ($held.Count -gt 0) {
        $heldFile = Join-Path $folder 'Workbook-NotImported.csv'
        Write-MigCsv -Rows $held.ToArray() -Path $heldFile
    }

    return [pscustomobject]@{
        Folder          = $folder
        Workbook        = $book.Path
        OldDomain       = $book.OldDomain
        NewDomain       = $book.NewDomain
        UpnMode         = $book.SuggestedUpnMode
        Lists           = $lists.ToArray()
        NotImported     = $held.ToArray()
        NotImportedFile = $heldFile
        Counts          = [pscustomobject]$counts
        Rows            = $review.ToArray()
    }
}
