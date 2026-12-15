<#
    Test helpers: build synthetic .xlsx workbooks and expanded DMF package
    folders from code.  Every value the tests write is made up.

        ConvertTo-TestSheetData  -- rows (arrays; $null = no cell) -> <sheetData> XML
        New-TestXlsx             -- write a workbook from sheetData XML (+ optional shared strings)
        New-TestPackage          -- write a package folder: Manifest.xml + one .xlsx per entity
#>

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function ConvertTo-TestXmlText {
    param([AllowEmptyString()][string]$Text)
    return [System.Security.SecurityElement]::Escape($Text)
}

function ConvertTo-TestSheetData {
    <#
        Rows of values -> inline-string cells, the way D365 writes them.
        A $null value writes no cell at all (a gap in the cell references).
    #>
    param([Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Rows)
    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.Append('<sheetData>')
    for ($r = 0; $r -lt $Rows.Count; $r++) {
        $rowNo = $r + 1
        [void]$sb.Append("<row r=`"$rowNo`">")
        $cells = @($Rows[$r])
        for ($c = 0; $c -lt $cells.Count; $c++) {
            if ($null -eq $cells[$c]) { continue }
            $ref = [string][char](65 + $c) + $rowNo
            [void]$sb.Append("<c r=`"$ref`" t=`"inlineStr`"><is><t>$(ConvertTo-TestXmlText ([string]$cells[$c]))</t></is></c>")
        }
        [void]$sb.Append('</row>')
    }
    [void]$sb.Append('</sheetData>')
    return $sb.ToString()
}

function New-TestXlsx {
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][AllowEmptyString()][string]$SheetData,
        [string]$SheetName = 'Sheet1',
        [string]$SharedStringsXml,              # the <si> elements, or $null for no sharedStrings part
        [string[]]$ExtraSheetNames = @()        # sheets placed BEFORE the data sheet (empty sheets)
    )
    $ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $rns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $parts = [ordered]@{}
    $parts['[Content_Types].xml'] = '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>'
    $parts['_rels/.rels'] = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'

    $sheetsXml = ''; $relsXml = ''
    $i = 0
    foreach ($extra in $ExtraSheetNames) {
        $i++
        $sheetsXml += "<sheet name=`"$(ConvertTo-TestXmlText $extra)`" sheetId=`"$i`" r:id=`"rIdX$i`"/>"
        $relsXml   += "<Relationship Id=`"rIdX$i`" Type=`"$rns/worksheet`" Target=`"/xl/worksheets/extra$i.xml`"/>"
        $parts["xl/worksheets/extra$i.xml"] = "<?xml version=`"1.0`" encoding=`"UTF-8`"?><worksheet xmlns=`"$ns`"><sheetData><row r=`"1`"><c r=`"A1`" t=`"inlineStr`"><is><t>WRONG</t></is></c></row></sheetData></worksheet>"
    }
    $i++
    # The data sheet lives at a non-default part name so the relationship has to be followed.
    $sheetsXml += "<sheet name=`"$(ConvertTo-TestXmlText $SheetName)`" sheetId=`"$i`" r:id=`"rId7`"/>"
    $relsXml   += "<Relationship Id=`"rId7`" Type=`"$rns/worksheet`" Target=`"worksheets/data.xml`"/>"
    if ($PSBoundParameters.ContainsKey('SharedStringsXml') -and $null -ne $SharedStringsXml) {
        $relsXml += "<Relationship Id=`"rId9`" Type=`"$rns/sharedStrings`" Target=`"sharedStrings.xml`"/>"
        $parts['xl/sharedStrings.xml'] = "<?xml version=`"1.0`" encoding=`"UTF-8`"?><sst xmlns=`"$ns`">$SharedStringsXml</sst>"
    }
    $parts['xl/workbook.xml'] = "<?xml version=`"1.0`" encoding=`"UTF-8`"?><workbook xmlns=`"$ns`" xmlns:r=`"$rns`"><sheets>$sheetsXml</sheets></workbook>"
    $parts['xl/_rels/workbook.xml.rels'] = "<?xml version=`"1.0`" encoding=`"UTF-8`"?><Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`">$relsXml</Relationships>"
    $parts['xl/worksheets/data.xml'] = "<?xml version=`"1.0`" encoding=`"UTF-8`"?><worksheet xmlns=`"$ns`" xmlns:r=`"$rns`">$SheetData</worksheet>"

    $dir = Split-Path $Path -Parent
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    $fs = [System.IO.File]::Open($Path, [System.IO.FileMode]::Create)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create, $false)
        try {
            foreach ($name in $parts.Keys) {
                $entry  = $zip.CreateEntry($name)
                $writer = New-Object System.IO.StreamWriter($entry.Open(), (New-Object System.Text.UTF8Encoding($false)))
                try { $writer.Write($parts[$name]) } finally { $writer.Dispose() }
            }
        } finally { $zip.Dispose() }
    } finally { $fs.Dispose() }
    return $Path
}

function New-TestPackage {
    <#
        Writes <Root>\<Name>\Manifest.xml (+ PackageHeader.xml) and one .xlsx
        per entity.  Entities: hashtables with Name, Rows (header row first),
        optional TargetEntity, optional NoFile = $true (listed, no data file).
    #>
    param(
        [Parameter(Mandatory)][string]$Root,
        [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory)][string]$DefinitionGroupName,
        [Parameter(Mandatory)][object[]]$Entities,
        [switch]$Utf16
    )
    $folder = Join-Path $Root $Name
    New-Item -ItemType Directory -Path $folder -Force | Out-Null
    $lines = ''
    $seq = 0
    foreach ($e in $Entities) {
        $seq++
        $safe  = ($e.Name.ToCharArray() | Where-Object { [System.IO.Path]::GetInvalidFileNameChars() -notcontains $_ }) -join ''
        $sheet = ($safe -replace '\s+', '_') + '$'
        $target = if ($e.ContainsKey('TargetEntity')) { "<TargetEntity>$($e.TargetEntity)</TargetEntity>" } else { '' }
        $lines += "<DataManagementPackageEntityData><EntityName>$(ConvertTo-TestXmlText $e.Name)</EntityName><ExcelSheetName>$(ConvertTo-TestXmlText $sheet)</ExcelSheetName><ExecutionUnit>1</ExecutionUnit><InputFilePath>$(ConvertTo-TestXmlText "$safe.xlsx")</InputFilePath><LevelInExecutionUnit>1</LevelInExecutionUnit><SequenceInLevel>$seq</SequenceInLevel><SourceFormat>EXCEL</SourceFormat>$target</DataManagementPackageEntityData>"
        if (-not ($e.ContainsKey('NoFile') -and $e.NoFile)) {
            [void](New-TestXlsx -Path (Join-Path $folder "$safe.xlsx") -SheetName ($sheet.TrimEnd('$')) -SheetData (ConvertTo-TestSheetData -Rows $e.Rows))
        }
    }
    $manifest = "<?xml version=`"1.0`" encoding=`"$(if ($Utf16) { 'utf-16' } else { 'utf-8' })`"?><DataManagementPackageManifest xmlns:i=`"http://www.w3.org/2001/XMLSchema-instance`" xmlns=`"http://schemas.microsoft.com/dynamics/2015/01/DataManagement`"><DefinitionGroupName>$(ConvertTo-TestXmlText $DefinitionGroupName)</DefinitionGroupName><Description>test</Description><PackageEntityList>$lines</PackageEntityList></DataManagementPackageManifest>"
    $enc = if ($Utf16) { [System.Text.Encoding]::Unicode } else { New-Object System.Text.UTF8Encoding($false) }
    [System.IO.File]::WriteAllText((Join-Path $folder 'Manifest.xml'), $manifest, $enc)
    [System.IO.File]::WriteAllText((Join-Path $folder 'PackageHeader.xml'), '<DataManagementPackageHeader xmlns="http://schemas.microsoft.com/dynamics/2015/01/DataManagement"><Description>test</Description><PackageType>DefinitionGroup</PackageType><PackageVersion>2</PackageVersion></DataManagementPackageHeader>', (New-Object System.Text.UTF8Encoding($false)))
    return $folder
}
