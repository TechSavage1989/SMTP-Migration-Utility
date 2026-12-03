# =============================================================================
# Report files without Office: Excel (.xlsx), Word (.docx) and PDF, written by the
# app itself, so they work on a server with nothing installed. Files only.
#
# Each writer takes the same table: -Headings (text per column), -Rows (one array
# of text per row) and -Classes (good, bad, warn, muted or '' per row, for the
# coloured mark), plus -Title, -Organization and -Meta (one line under the title).
# =============================================================================

function ConvertTo-MigXmlText {
    # Text that is safe inside an XML element: escaped, with characters XML does not allow removed.
    param([AllowNull()][AllowEmptyString()][string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    $clean = [regex]::Replace($Text, '[^\u0009\u000A\u000D\u0020-\uD7FF\uE000-\uFFFD]', '')
    return [System.Security.SecurityElement]::Escape($clean)
}

function Write-MigZipFile {
    # Writes a zip from an ordered list of @{ Name; Text } parts (UTF-8, no byte order mark).
    param([Parameter(Mandatory = $true)][string]$Path, [Parameter(Mandatory = $true)][object[]]$Parts)
    try {
        Add-Type -AssemblyName System.IO.Compression -ErrorAction Stop
        Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop
    }
    catch { throw 'This format needs .NET Framework 4.5 or later on this computer. Choose the web page or CSV instead.' }
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $file = [System.IO.File]::Open($Path, [System.IO.FileMode]::Create, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($file, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($part in $Parts) {
                $entry = $zip.CreateEntry([string]$part.Name)
                $stream = $entry.Open()
                try {
                    $bytes = $utf8.GetBytes([string]$part.Text)
                    $stream.Write($bytes, 0, $bytes.Length)
                }
                finally { $stream.Dispose() }
            }
        }
        finally { $zip.Dispose() }
    }
    finally { $file.Dispose() }
}

function ConvertTo-MigXlsxColumnName {
    # 1 -> A, 27 -> AA.
    param([int]$Number)
    $name = ''
    while ($Number -gt 0) {
        $rest = ($Number - 1) % 26
        $name = [string][char](65 + $rest) + $name
        $Number = [int][Math]::Floor(($Number - 1) / 26)
    }
    return $name
}

function Write-MigXlsxFile {
    <#
        An Excel workbook: the table on the first sheet (headings in row 1, frozen, with filter
        buttons), and what the report is on a second sheet. Every cell is stored as text, so a
        value that starts with = is never run as a formula.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [string]$Title, [string]$Organization, [string]$Meta,
        [string[]]$Headings, [object[]]$Rows
    )
    $x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    $cellText = {
        param([string]$Ref, [string]$Text, [int]$Style)
        if ($Text.Length -gt 32000) { $Text = $Text.Substring(0, 32000) }
        $styleAttr = ''
        if ($Style) { $styleAttr = ' s="' + $Style + '"' }
        return '<c r="' + $Ref + '" t="inlineStr"' + $styleAttr + '><is><t xml:space="preserve">' + (ConvertTo-MigXmlText $Text) + '</t></is></c>'
    }
    $count = @($Headings).Count
    $widths = New-Object 'System.Collections.Generic.List[int]'
    for ($c = 0; $c -lt $count; $c++) { $widths.Add([Math]::Min(60, [Math]::Max(8, ([string]$Headings[$c]).Length + 4))) }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<row r="1">')
    for ($c = 0; $c -lt $count; $c++) { [void]$sb.Append((& $cellText "$(ConvertTo-MigXlsxColumnName ($c + 1))1" ([string]$Headings[$c]) 1)) }
    [void]$sb.Append('</row>')
    $n = 1
    foreach ($row in @($Rows)) {
        $n++
        [void]$sb.Append("<row r=`"$n`">")
        for ($c = 0; $c -lt $count; $c++) {
            $v = [string]@($row)[$c]
            if ($v -eq '') { continue }
            if ($v.Length + 2 -gt $widths[$c]) { $widths[$c] = [Math]::Min(60, $v.Length + 2) }
            [void]$sb.Append((& $cellText "$(ConvertTo-MigXlsxColumnName ($c + 1))$n" $v 0))
        }
        [void]$sb.Append('</row>')
    }
    $cols = New-Object System.Text.StringBuilder
    for ($c = 0; $c -lt $count; $c++) { [void]$cols.Append("<col min=`"$($c + 1)`" max=`"$($c + 1)`" width=`"$($widths[$c])`" customWidth=`"1`"/>") }
    $last = "$(ConvertTo-MigXlsxColumnName ([Math]::Max(1, $count)))$n"
    $sheet1 = $x + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
        "<cols>$($cols.ToString())</cols><sheetData>$($sb.ToString())</sheetData><autoFilter ref=`"A1:$last`"/></worksheet>"

    $about = New-Object System.Text.StringBuilder
    $line = 0
    foreach ($pair in @(@('Report', $Title), @('Organization', $Organization), @('Details', $Meta), @('Made with', 'SMTP Migration Utility'))) {
        if (-not [string]$pair[1]) { continue }
        $line++
        $labelCell = & $cellText ('A' + $line) ([string]$pair[0]) 1
        $valueCell = & $cellText ('B' + $line) ([string]$pair[1]) 0
        [void]$about.Append('<row r="' + $line + '">' + $labelCell + $valueCell + '</row>')
    }
    $sheet2 = $x + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="1" max="1" width="16" customWidth="1"/><col min="2" max="2" width="90" customWidth="1"/></cols>' +
        "<sheetData>$($about.ToString())</sheetData></worksheet>"

    $styles = $x + '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<fonts count="2"><font><sz val="10"/><name val="Segoe UI"/></font><font><b/><sz val="10"/><name val="Segoe UI"/></font></fonts>' +
        '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFEEF1F6"/><bgColor indexed="64"/></patternFill></fill></fills>' +
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs>' +
        '</styleSheet>'
    $parts = @(
        @{ Name = '[Content_Types].xml'; Text = $x + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>' },
        @{ Name = '_rels/.rels'; Text = $x + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' },
        @{ Name = 'xl/workbook.xml'; Text = $x + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Report" sheetId="1" r:id="rId1"/><sheet name="About" sheetId="2" r:id="rId2"/></sheets></workbook>' },
        @{ Name = 'xl/_rels/workbook.xml.rels'; Text = $x + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' },
        @{ Name = 'xl/styles.xml'; Text = $styles },
        @{ Name = 'xl/worksheets/sheet1.xml'; Text = $sheet1 },
        @{ Name = 'xl/worksheets/sheet2.xml'; Text = $sheet2 }
    )
    Write-MigZipFile -Path $Path -Parts $parts
}

function Write-MigDocxFile {
    # A Word document: the title, one line of details and the table, on landscape pages with
    # the heading row repeated on every page.
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [string]$Title, [string]$Organization, [string]$Meta,
        [string[]]$Headings, [object[]]$Rows, [string[]]$Classes
    )
    $x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    $fills = @{ good = 'E3F4EA'; bad = 'FCE6E5'; warn = 'FFF3DC'; muted = 'EEF1F6' }
    $para = {
        param([string]$Text, [int]$Size, [switch]$Bold, [string]$Color)
        $look = ''
        if ($Bold) { $look += '<w:b/>' }
        if ($Color) { $look += '<w:color w:val="' + $Color + '"/>' }
        return '<w:p><w:pPr><w:spacing w:after="60"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Segoe UI" w:hAnsi="Segoe UI" w:cs="Segoe UI"/>' + $look + '<w:sz w:val="' + $Size + '"/></w:rPr><w:t xml:space="preserve">' + (ConvertTo-MigXmlText $Text) + '</w:t></w:r></w:p>'
    }
    $cell = {
        param([string]$Text, [switch]$Bold, [string]$Fill)
        $shade = ''
        if ($Fill) { $shade = '<w:shd w:val="clear" w:color="auto" w:fill="' + $Fill + '"/>' }
        $weight = ''
        if ($Bold) { $weight = '<w:b/>' }
        return '<w:tc><w:tcPr>' + $shade + '</w:tcPr><w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Segoe UI" w:hAnsi="Segoe UI" w:cs="Segoe UI"/>' + $weight + '<w:sz w:val="15"/></w:rPr><w:t xml:space="preserve">' + (ConvertTo-MigXmlText $Text) + '</w:t></w:r></w:p></w:tc>'
    }
    $count = [Math]::Max(1, @($Headings).Count)
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append($x)
    [void]$sb.Append('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>')
    if ($Organization) { [void]$sb.Append((& $para $Organization 22 -Bold -Color '2B5FD9')) }
    [void]$sb.Append((& $para $Title 36 -Bold))
    if ($Meta) { [void]$sb.Append((& $para $Meta 18 -Color '5B6577')) }
    [void]$sb.Append('<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders>')
    foreach ($edge in @('top', 'left', 'bottom', 'right', 'insideH', 'insideV')) { [void]$sb.Append("<w:$edge w:val=`"single`" w:sz=`"4`" w:space=`"0`" w:color=`"D9DEE7`"/>") }
    [void]$sb.Append('</w:tblBorders><w:tblCellMar><w:left w:w="70" w:type="dxa"/><w:right w:w="70" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>')
    $gridWidth = [int][Math]::Floor(15398 / $count)
    for ($c = 0; $c -lt $count; $c++) { [void]$sb.Append("<w:gridCol w:w=`"$gridWidth`"/>") }
    [void]$sb.Append('</w:tblGrid><w:tr><w:trPr><w:tblHeader/></w:trPr>')
    for ($c = 0; $c -lt $count; $c++) { [void]$sb.Append((& $cell ([string]@($Headings)[$c]) -Bold -Fill 'EEF1F6')) }
    [void]$sb.Append('</w:tr>')
    $n = 0
    foreach ($row in @($Rows)) {
        $class = ''
        if ($Classes -and $n -lt $Classes.Count) { $class = [string]$Classes[$n] }
        $n++
        [void]$sb.Append('<w:tr><w:trPr><w:cantSplit/></w:trPr>')
        for ($c = 0; $c -lt $count; $c++) {
            $fill = ''
            if ($c -eq 0 -and $class -and $fills.ContainsKey($class)) { $fill = $fills[$class] }
            [void]$sb.Append((& $cell ([string]@($row)[$c]) -Fill $fill))
        }
        [void]$sb.Append('</w:tr>')
    }
    [void]$sb.Append('</w:tbl>')
    [void]$sb.Append((& $para 'SMTP Migration Utility' 16 -Color '5B6577'))
    [void]$sb.Append('<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr></w:body></w:document>')
    $parts = @(
        @{ Name = '[Content_Types].xml'; Text = $x + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>' },
        @{ Name = '_rels/.rels'; Text = $x + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>' },
        @{ Name = 'word/document.xml'; Text = $sb.ToString() }
    )
    Write-MigZipFile -Path $Path -Parts $parts
}

function Split-MigPdfText {
    # Breaks text into lines of at most -Width characters, at spaces where it can.
    param([AllowEmptyString()][string]$Text, [int]$Width)
    if ($Width -lt 1) { $Width = 1 }
    $lines = New-Object System.Collections.Generic.List[string]
    $current = ''
    foreach ($word in ([string]$Text).Split(' ')) {
        $w = $word
        while ($w.Length -gt $Width) {
            if ($current) { $lines.Add($current); $current = '' }
            $lines.Add($w.Substring(0, $Width))
            $w = $w.Substring($Width)
        }
        if (-not $current) { $current = $w }
        elseif (($current.Length + 1 + $w.Length) -le $Width) { $current = "$current $w" }
        else { $lines.Add($current); $current = $w }
    }
    if ($current -or $lines.Count -eq 0) { $lines.Add($current) }
    return $lines.ToArray()
}

function Write-MigPdfFile {
    <#
        A PDF written directly (no printer driver, no Office): landscape A4, the table in a
        fixed-width font so columns line up, the heading row on every page, a coloured mark per
        row and page numbers. Characters outside Western European (Windows-1252) print as "?".
    #>
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [string]$Title, [string]$Organization, [string]$Meta,
        [string[]]$Headings, [object[]]$Rows, [string[]]$Classes
    )
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    $enc = [System.Text.Encoding]::GetEncoding(1252)
    $num = { param($n) return ([double]$n).ToString('0.##', $inv) }
    $pdfText = {
        # Text as a PDF string: one byte per character, with the three special characters escaped.
        param([string]$s)
        $s = [regex]::Replace([string]$s, '[\x00-\x1F\x7F]', ' ')
        $s = $enc.GetString($enc.GetBytes($s))
        return '(' + $s.Replace('\', '\\').Replace('(', '\(').Replace(')', '\)') + ')'
    }
    $pageW = 842.0; $pageH = 595.0; $margin = 28.0
    $size = 7.0; $charW = $size * 0.6; $lead = 8.6
    $maxChars = [int][Math]::Floor(($pageW - 2 * $margin - 6) / $charW)
    $count = [Math]::Max(1, @($Headings).Count)

    # Column widths in characters: as wide as the content needs (up to 48), shrunk to fit the page.
    $want = New-Object 'System.Collections.Generic.List[int]'
    for ($c = 0; $c -lt $count; $c++) { $want.Add([Math]::Max(4, ([string]@($Headings)[$c]).Length)) }
    foreach ($row in @($Rows)) {
        for ($c = 0; $c -lt $count; $c++) {
            $len = ([string]@($row)[$c]).Length
            if ($len -gt $want[$c]) { $want[$c] = [Math]::Min(48, $len) }
        }
    }
    $gap = 2
    $room = $maxChars - ($gap * ($count - 1))
    $sum = 0
    foreach ($w in $want) { $sum += $w }
    if ($sum -gt $room -and $sum -gt 0) {
        $scaled = New-Object 'System.Collections.Generic.List[int]'
        foreach ($w in $want) { $scaled.Add([Math]::Max(3, [int][Math]::Floor($w * $room / $sum))) }
        $want = $scaled
    }
    $starts = New-Object 'System.Collections.Generic.List[int]'
    $at = 0
    foreach ($w in $want) { $starts.Add($at); $at += $w + $gap }

    $colours = @{ good = '0.118 0.498 0.31'; bad = '0.761 0.192 0.169'; warn = '0.541 0.353 0.031'; muted = '0.604 0.639 0.69' }
    $pages = New-Object System.Collections.Generic.List[object]
    $page = $null
    $y = 0.0
    $left = $margin + 6
    $newPage = {
        $sb = New-Object System.Text.StringBuilder
        $pages.Add($sb)
        $top = $pageH - $margin
        if ($pages.Count -eq 1) {
            if ($Organization) { [void]$sb.Append("0.169 0.373 0.851 rg BT /F4 10 Tf 1 0 0 1 $(& $num $margin) $(& $num ($top - 10)) Tm $(& $pdfText $Organization) Tj ET 0 g`n"); $top -= 16 }
            [void]$sb.Append("BT /F4 15 Tf 1 0 0 1 $(& $num $margin) $(& $num ($top - 14)) Tm $(& $pdfText $Title) Tj ET`n"); $top -= 22
            if ($Meta) { [void]$sb.Append("0.357 0.396 0.467 rg BT /F3 8.5 Tf 1 0 0 1 $(& $num $margin) $(& $num ($top - 9)) Tm $(& $pdfText $Meta) Tj ET 0 g`n"); $top -= 16 }
            $top -= 4
        }
        # Heading row: a grey band, bold text, wrapped like any other row.
        $headLines = 1
        $wrapped = @()
        for ($c = 0; $c -lt $count; $c++) {
            $w = @(Split-MigPdfText -Text ([string]@($Headings)[$c]) -Width $want[$c])
            $wrapped += , $w
            if ($w.Count -gt $headLines) { $headLines = $w.Count }
        }
        $bandH = ($headLines * $lead) + 5
        [void]$sb.Append("0.933 0.945 0.965 rg $(& $num $margin) $(& $num ($top - $bandH)) $(& $num ($pageW - 2 * $margin)) $(& $num $bandH) re f 0 g`n")
        for ($c = 0; $c -lt $count; $c++) {
            for ($l = 0; $l -lt $wrapped[$c].Count; $l++) {
                [void]$sb.Append("BT /F2 $(& $num $size) Tf 1 0 0 1 $(& $num ($left + $starts[$c] * $charW)) $(& $num ($top - 8 - $l * $lead)) Tm $(& $pdfText $wrapped[$c][$l]) Tj ET`n")
            }
        }
        return ($top - $bandH - 3)
    }
    $y = & $newPage
    $page = $pages[$pages.Count - 1]
    $n = 0
    foreach ($row in @($Rows)) {
        $class = ''
        if ($Classes -and $n -lt $Classes.Count) { $class = [string]$Classes[$n] }
        $n++
        $cells = @()
        $lines = 1
        for ($c = 0; $c -lt $count; $c++) {
            $w = @(Split-MigPdfText -Text ([regex]::Replace([string]@($row)[$c], '\s+', ' ')) -Width $want[$c])
            if ($w.Count -gt 12) { $w = @($w[0..10]) + @('...') }
            $cells += , $w
            if ($w.Count -gt $lines) { $lines = $w.Count }
        }
        $rowH = ($lines * $lead) + 3
        if (($y - $rowH) -lt ($margin + 14)) { $y = & $newPage; $page = $pages[$pages.Count - 1] }
        if ($class -and $colours.ContainsKey($class)) { [void]$page.Append("$($colours[$class]) rg $(& $num $margin) $(& $num ($y - $rowH + 2)) 2.5 $(& $num ($rowH - 3)) re f 0 g`n") }
        for ($c = 0; $c -lt $count; $c++) {
            for ($l = 0; $l -lt $cells[$c].Count; $l++) {
                if (-not $cells[$c][$l]) { continue }
                [void]$page.Append("BT /F1 $(& $num $size) Tf 1 0 0 1 $(& $num ($left + $starts[$c] * $charW)) $(& $num ($y - 7 - $l * $lead)) Tm $(& $pdfText $cells[$c][$l]) Tj ET`n")
            }
        }
        $y -= $rowH
        [void]$page.Append("0.851 0.871 0.906 RG 0.4 w $(& $num $margin) $(& $num ($y + 1)) m $(& $num ($pageW - $margin)) $(& $num ($y + 1)) l S`n")
    }
    for ($p = 0; $p -lt $pages.Count; $p++) {
        [void]$pages[$p].Append("0.357 0.396 0.467 rg BT /F3 7.5 Tf 1 0 0 1 $(& $num $margin) $(& $num ($margin - 10)) Tm $(& $pdfText "SMTP Migration Utility    Page $($p + 1) of $($pages.Count)") Tj ET 0 g`n")
    }

    # The file: catalog, page tree, four standard fonts, then a page and its content per page.
    $out = New-Object System.IO.MemoryStream
    $offsets = New-Object 'System.Collections.Generic.List[long]'
    $write = { param([string]$s) $b = $enc.GetBytes($s); $out.Write($b, 0, $b.Length) }
    $object = { param([int]$Id, [string]$Body) $offsets.Add($out.Position); & $write "$Id 0 obj`n$Body`nendobj`n" }
    & $write "%PDF-1.4`n"
    $kids = @()
    for ($p = 0; $p -lt $pages.Count; $p++) { $kids += "$(7 + 2 * $p) 0 R" }
    & $object 1 '<< /Type /Catalog /Pages 2 0 R >>'
    & $object 2 "<< /Type /Pages /Kids [$($kids -join ' ')] /Count $($pages.Count) >>"
    & $object 3 '<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding >>'
    & $object 4 '<< /Type /Font /Subtype /Type1 /BaseFont /Courier-Bold /Encoding /WinAnsiEncoding >>'
    & $object 5 '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>'
    & $object 6 '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>'
    for ($p = 0; $p -lt $pages.Count; $p++) {
        $content = $pages[$p].ToString()
        & $object (7 + 2 * $p) "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 $(& $num $pageW) $(& $num $pageH)] /Resources << /Font << /F1 3 0 R /F2 4 0 R /F3 5 0 R /F4 6 0 R >> >> /Contents $(8 + 2 * $p) 0 R >>"
        & $object (8 + 2 * $p) "<< /Length $($enc.GetByteCount($content)) >>`nstream`n$content`nendstream"
    }
    $xref = $out.Position
    $total = $offsets.Count + 1
    & $write "xref`n0 $total`n0000000000 65535 f `n"
    foreach ($o in $offsets) { & $write ($o.ToString('0000000000', $inv) + " 00000 n `n") }
    & $write "trailer`n<< /Size $total /Root 1 0 R >>`nstartxref`n$xref`n%%EOF`n"
    [System.IO.File]::WriteAllBytes($Path, $out.ToArray())
    $out.Dispose()
}
