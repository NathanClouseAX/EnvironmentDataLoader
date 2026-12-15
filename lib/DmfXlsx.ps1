<#
.SYNOPSIS
    Minimal .xlsx reader for DMF package data files -- no Excel, no COM, no
    ImportExcel module.

.DESCRIPTION
    An .xlsx file is a zip of XML parts.  This reader opens it with
    System.IO.Compression and reads only what a DMF data file needs:

        xl/workbook.xml              -- sheet names and relationship ids
        xl/_rels/workbook.xml.rels   -- relationship id -> worksheet part
        xl/sharedStrings.xml         -- the shared string table (optional)
        xl/worksheets/sheetN.xml     -- the cells (streamed with XmlReader)

    Dot-source this file to import:

        ConvertFrom-DmfCellReference -- 'AB12' -> zero-based column index 27
        ConvertTo-DmfColumnLetter    -- 27 -> 'AB'
        Get-DmfXlsxSheetNames        -- sheet names in workbook order
        Read-DmfXlsxTable            -- one sheet as a header row + records

    Cell handling
    -------------
      t="s"          shared string (rich-text runs concatenated, phonetic runs skipped)
      t="inlineStr"  inline string (same run handling); D365 exports write every cell this way
      t="str"        formula result text
      t="b"          boolean -> 'true' / 'false'
      t="e"          error text as stored ('#N/A')
      t="n" / none   the raw <v> text ('1.5E-2' stays '1.5E-2')
      t="d"          ISO date text as stored
    Every value is a string; an empty or missing cell is ''.  Cell references
    are honoured, so gaps (a row that skips column C) land in the right
    column; a cell without a reference takes the next column.

    Not handled: date-formatted numeric cells come through as the raw serial
    number (the number format lives in styles.xml, which is not read), and
    formulas are not evaluated (the cached value is used).  D365 writes dates
    as text, so neither affects an unedited export.
#>

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem


function ConvertFrom-DmfCellReference {
    <#
    .SYNOPSIS  Zero-based column index of a cell reference ('A1' -> 0, 'AA7' -> 26); -1 if unparsable.
    #>
    param([AllowEmptyString()][AllowNull()][string]$Reference)
    if ([string]::IsNullOrEmpty($Reference)) { return -1 }
    $m = [regex]::Match($Reference, '^\$?([A-Za-z]{1,3})\$?\d*$')
    if (-not $m.Success) { return -1 }
    $n = 0
    foreach ($ch in $m.Groups[1].Value.ToUpperInvariant().ToCharArray()) { $n = ($n * 26) + ([int]$ch - [int][char]'A' + 1) }
    return ($n - 1)
}


function ConvertTo-DmfColumnLetter {
    <#
    .SYNOPSIS  Column letters for a zero-based index (0 -> 'A', 27 -> 'AB').
    #>
    param([Parameter(Mandatory)][int]$Index)
    $n = $Index + 1
    $s = ''
    while ($n -gt 0) {
        $r = ($n - 1) % 26
        $s = [string][char]([int][char]'A' + $r) + $s
        $n = [int][Math]::Floor(($n - 1) / 26)
    }
    return $s
}


function Open-DmfXlsxArchive {
    # FileShare.ReadWrite so a workbook that is open in Excel can still be read.
    param([Parameter(Mandatory)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "Workbook not found: '$Path'" }
    $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try { return New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read, $false) }
    catch { $fs.Dispose(); throw "'$Path' is not a readable .xlsx (zip) file: $($_.Exception.Message)" }
}


function Get-DmfXlsxEntryMap {
    # Part name -> zip entry, case-insensitive, forward slashes, no leading slash.
    param([Parameter(Mandatory)]$Archive)
    $map = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($e in $Archive.Entries) {
        $name = ($e.FullName -replace '\\', '/').TrimStart('/')
        if (-not $map.ContainsKey($name)) { $map[$name] = $e }
    }
    return $map
}


function Get-DmfXlsxPartXml {
    # Loads one part as an XmlDocument; $null when the part does not exist.
    param([Parameter(Mandatory)]$EntryMap, [Parameter(Mandatory)][string]$PartName)
    if (-not $EntryMap.ContainsKey($PartName)) { return $null }
    $stream = $EntryMap[$PartName].Open()
    try {
        $reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::UTF8, $true)
        try { $text = $reader.ReadToEnd() } finally { $reader.Dispose() }
    } finally { $stream.Dispose() }
    $doc = New-Object System.Xml.XmlDocument
    $doc.XmlResolver = $null
    $doc.LoadXml($text)
    return $doc
}


function Get-DmfXlsxRunText {
    <#
    .SYNOPSIS  Text of a shared string item (<si>): plain <t>, or every rich-text run's <t>, phonetic runs skipped.
    #>
    param([Parameter(Mandatory)]$Node)
    $sb = [System.Text.StringBuilder]::new()
    foreach ($t in $Node.SelectNodes(".//*[local-name()='t'][not(ancestor::*[local-name()='rPh'])]")) { [void]$sb.Append($t.InnerText) }
    return $sb.ToString()
}


function Get-DmfXlsxWorkbookSheets {
    # Sheet name + worksheet part name, in workbook order.
    param([Parameter(Mandatory)]$EntryMap)
    $wb = Get-DmfXlsxPartXml -EntryMap $EntryMap -PartName 'xl/workbook.xml'
    if ($null -eq $wb) { throw 'xl/workbook.xml is missing; not a spreadsheet.' }

    $targets = @{}
    $rels = Get-DmfXlsxPartXml -EntryMap $EntryMap -PartName 'xl/_rels/workbook.xml.rels'
    if ($null -ne $rels) {
        foreach ($r in $rels.SelectNodes("//*[local-name()='Relationship']")) {
            $target = [string]$r.GetAttribute('Target')
            $part = if ($target.StartsWith('/')) { $target.TrimStart('/') } else { 'xl/' + $target }
            # collapse 'xl/../x' style targets
            while ($part -match '[^/]+/\.\./') { $part = $part -replace '[^/]+/\.\./', '' }
            $targets[[string]$r.GetAttribute('Id')] = $part
        }
    }

    $relNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $sheets = [System.Collections.Generic.List[pscustomobject]]::new()
    $i = 0
    foreach ($s in $wb.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']")) {
        $i++
        $rid  = $s.GetAttribute('id', $relNs)
        $part = if ($rid -and $targets.ContainsKey($rid)) { $targets[$rid] } else { "xl/worksheets/sheet$i.xml" }
        $sheets.Add([pscustomobject]@{ Name = [string]$s.GetAttribute('name'); Part = $part })
    }
    return $sheets.ToArray()
}


function Get-DmfXlsxSheetNames {
    <#
    .SYNOPSIS  Sheet names of a workbook, in workbook order.
    #>
    param([Parameter(Mandatory)][string]$Path)
    $zip = Open-DmfXlsxArchive -Path $Path
    try { return @(Get-DmfXlsxWorkbookSheets -EntryMap (Get-DmfXlsxEntryMap -Archive $zip) | ForEach-Object { $_.Name }) }
    finally { $zip.Dispose() }
}


function Get-DmfXlsxSharedStrings {
    param([Parameter(Mandatory)]$EntryMap)
    $list = [System.Collections.Generic.List[string]]::new()
    $doc = Get-DmfXlsxPartXml -EntryMap $EntryMap -PartName 'xl/sharedStrings.xml'
    if ($null -eq $doc) { return ,$list }
    foreach ($si in $doc.SelectNodes("/*[local-name()='sst']/*[local-name()='si']")) { $list.Add((Get-DmfXlsxRunText -Node $si)) }
    return ,$list
}


function Read-DmfXlsxTable {
    <#
    .SYNOPSIS
        Reads one worksheet as a table: row 1 is the header, every later
        non-empty row is a record.

    .PARAMETER SheetName
        Preferred sheet.  Matched case-insensitively, ignoring a trailing '$'
        and treating spaces and underscores alike (a DMF manifest names the
        sheet 'Customer_groups$').  Falls back to the first sheet.

    .OUTPUTS
        [pscustomobject]  Path, SheetName, Columns (header names in column
        order), Records (one [pscustomobject] per data row, every column
        present, values as strings, '' when empty), RowCount, Warnings
    #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [string]$SheetName
    )

    $warnings = [System.Collections.Generic.List[string]]::new()
    $zip = Open-DmfXlsxArchive -Path $Path
    try {
        $entries = Get-DmfXlsxEntryMap -Archive $zip
        $sheets  = @(Get-DmfXlsxWorkbookSheets -EntryMap $entries)
        if ($sheets.Count -eq 0) { throw "'$Path' has no worksheets." }

        $sheet = $sheets[0]
        if ($SheetName) {
            $norm = { param($n) ([string]$n).Trim().TrimEnd('$').Replace(' ', '_').ToUpperInvariant() }
            $want = & $norm $SheetName
            $hit  = @($sheets | Where-Object { (& $norm $_.Name) -eq $want })
            if ($hit.Count -gt 0) { $sheet = $hit[0] }
        }
        if (-not $entries.ContainsKey($sheet.Part)) { throw "Worksheet part '$($sheet.Part)' for sheet '$($sheet.Name)' is missing from '$Path'." }

        $shared = Get-DmfXlsxSharedStrings -EntryMap $entries

        # -- Stream the cells: row index -> (column index -> text) -----------
        # A small state machine over XmlReader, everything inline: a function
        # call, an XElement, a type-literal lookup, a [ref] argument or a
        # generic-collection method call per cell is slow in PowerShell (plain
        # hashtables are fast), and a large export has millions of cells.
        $header  = $null                                              # row 1 (column index -> text)
        $rows    = [System.Collections.Generic.List[object]]::new()   # data rows (hashtables)
        $current = $null; $currentIndex = 0; $lastRowIndex = 0; $nextCol = 0
        $digits   = '0123456789'.ToCharArray()
        $colCache = @{}
        $ntElement = [System.Xml.XmlNodeType]::Element
        $ntEnd     = [System.Xml.XmlNodeType]::EndElement
        $inCell = $false; $inPhonetic = $false; $inInline = $false
        $cellCol = 0; $cellType = ''; $cellV = $null; $cellText = $null

        $settings = New-Object System.Xml.XmlReaderSettings
        $settings.DtdProcessing  = [System.Xml.DtdProcessing]::Prohibit
        $settings.XmlResolver    = $null
        $settings.IgnoreComments = $true
        $settings.IgnoreWhitespace = $true    # significant (xml:space) whitespace inside <t> is still read
        $stream = $entries[$sheet.Part].Open()
        $reader = [System.Xml.XmlReader]::Create($stream, $settings)
        try {
            $ok = $reader.Read()
            while ($ok) {
                $nt = $reader.NodeType
                if ($nt -eq $ntElement) {
                    $ln = $reader.LocalName
                    if ($ln -eq 'c' -and $null -ne $current) {
                        $cellCol = -1
                        $ref = $reader.GetAttribute('r')
                        if ($ref) {
                            $letters = $ref.TrimEnd($digits)
                            $cached = $colCache[$letters]
                            if ($null -ne $cached) { $cellCol = $cached }
                            else {
                                $cellCol = ConvertFrom-DmfCellReference -Reference $letters
                                $colCache[$letters] = $cellCol
                            }
                        }
                        if ($cellCol -lt 0) { $cellCol = $nextCol }
                        $nextCol = $cellCol + 1
                        $cellType = $reader.GetAttribute('t')
                        $cellV = $null; $cellText = $null
                        if ($reader.IsEmptyElement) { $current[$cellCol] = '' } else { $inCell = $true }
                    }
                    elseif ($inCell -and $ln -eq 'v') {
                        $cellV = $reader.ReadElementContentAsString(); $ok = -not $reader.EOF; continue
                    }
                    elseif ($inCell -and $ln -eq 't' -and $inInline -and -not $inPhonetic) {
                        $piece = $reader.ReadElementContentAsString()
                        $cellText = if ($null -eq $cellText) { $piece } else { $cellText + $piece }
                        $ok = -not $reader.EOF; continue
                    }
                    elseif ($inCell -and $ln -eq 'is')  { if (-not $reader.IsEmptyElement) { $inInline = $true } }
                    elseif ($inCell -and $ln -eq 'rPh') { if (-not $reader.IsEmptyElement) { $inPhonetic = $true } }
                    elseif ($ln -eq 'row') {
                        if ($null -ne $current) {
                            if ($currentIndex -eq 1) { $header = $current } elseif ($currentIndex -gt 1) { $rows.Add($current) }
                        }
                        $rAttr = $reader.GetAttribute('r')
                        $currentIndex = if ($rAttr -and $rAttr -match '^\d{1,9}$') { [int]$rAttr } else { $lastRowIndex + 1 }
                        $lastRowIndex = $currentIndex
                        $current = @{}
                        $nextCol = 0
                    }
                }
                elseif ($nt -eq $ntEnd -and $inCell) {
                    $ln = $reader.LocalName
                    if ($ln -eq 'c') {
                        $inCell = $false; $inInline = $false; $inPhonetic = $false
                        if ($cellType -eq 's') {
                            $value = ''
                            if ($null -ne $cellV -and $cellV.Trim() -ne '') {
                                if ($cellV -notmatch '^\s*\d{1,9}\s*$' -or [int]$cellV -ge $shared.Count) {
                                    throw "Cell $(ConvertTo-DmfColumnLetter $cellCol)$currentIndex refers to shared string '$cellV', which does not exist ($($shared.Count) shared strings)."
                                }
                                $value = $shared[[int]$cellV]
                            }
                        }
                        elseif ($cellType -eq 'inlineStr') { $value = if ($null -ne $cellText) { $cellText } elseif ($null -ne $cellV) { $cellV } else { '' } }
                        elseif ($cellType -eq 'b')         { $value = if ($cellV -eq '1') { 'true' } elseif ($cellV -eq '0') { 'false' } elseif ($null -ne $cellV) { $cellV } else { '' } }
                        else                               { $value = if ($null -ne $cellV) { $cellV } elseif ($null -ne $cellText) { $cellText } else { '' } }
                        $current[$cellCol] = $value
                    }
                    elseif ($ln -eq 'is')  { $inInline = $false }
                    elseif ($ln -eq 'rPh') { $inPhonetic = $false }
                }
                $ok = $reader.Read()
            }
            if ($null -ne $current) {
                if ($currentIndex -eq 1) { $header = $current } elseif ($currentIndex -gt 1) { $rows.Add($current) }
            }
        } finally {
            $reader.Dispose(); $stream.Dispose()
        }

        # -- Header -> column names ------------------------------------------
        $columns = [System.Collections.Generic.List[object]]::new()      # @{ Index; Name }
        $taken   = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        if ($null -ne $header) {
            foreach ($kv in @($header.GetEnumerator() | Sort-Object -Property Key)) {
                $name = ([string]$kv.Value).Trim()
                if ($name -eq '') { continue }
                if (-not $taken.Add($name)) {
                    $n = 2
                    while (-not $taken.Add("${name}_$n")) { $n++ }
                    $warnings.Add("Duplicate column header '$name' in column $(ConvertTo-DmfColumnLetter $kv.Key); read as '${name}_$n'.")
                    $name = "${name}_$n"
                }
                $columns.Add([pscustomobject]@{ Index = $kv.Key; Name = $name })
            }
        }
        $known = [System.Collections.Generic.HashSet[int]]::new()
        foreach ($c in $columns) { [void]$known.Add([int]$c.Index) }
        # Plain arrays in the per-cell loop: property access on objects is slow.
        $colIdx   = [int[]]@($columns | ForEach-Object { [int]$_.Index })
        $colNames = [string[]]@($columns | ForEach-Object { [string]$_.Name })
        $width    = $colIdx.Length

        # -- Rows -> records -------------------------------------------------
        $records = [System.Collections.Generic.List[object]]::new()
        $dropped = 0
        foreach ($row in $rows) {
            $rec = [ordered]@{}; $any = $false; $hits = 0
            for ($i = 0; $i -lt $width; $i++) {
                $v = $row[$colIdx[$i]]
                if ($null -ne $v) {
                    $hits++
                    $rec[$colNames[$i]] = $v
                    if ($v.Length -gt 0) { $any = $true }
                } else { $rec[$colNames[$i]] = '' }
            }
            if ($row.Count -gt $hits) {
                foreach ($kv in $row.GetEnumerator()) { if ($kv.Value -ne '' -and -not $known.Contains($kv.Key)) { $dropped++ } }
            }
            if ($any) { $records.Add([pscustomobject]$rec) }
        }
        if ($dropped -gt 0) { $warnings.Add("$dropped value(s) in columns without a header were ignored.") }
        if ($null -eq $header -and $rows.Count -gt 0) { $warnings.Add('Row 1 (the header) is missing; no records could be read.') }

        return [pscustomobject]@{
            Path      = $Path
            SheetName = $sheet.Name
            Columns   = @($columns | ForEach-Object { $_.Name })
            Records   = $records.ToArray()
            RowCount  = $records.Count
            Warnings  = $warnings.ToArray()
        }
    } finally {
        $zip.Dispose()
    }
}
