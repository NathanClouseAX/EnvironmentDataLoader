#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }
<#
    Unit tests for lib/DmfXlsx.ps1 (the .xlsx reader).  Every workbook is
    built from code into $TestDrive; the values are made up.
#>
Set-StrictMode -Version Latest

BeforeAll {
    $repoRoot = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
    . (Join-Path $repoRoot 'lib\DmfXlsx.ps1')
    . (Join-Path $repoRoot 'tests\fixtures\packages\New-TestPackage.ps1')
    $Script:LineWidth = 80
    $Script:Version   = 'test'

    $ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $xlsx = Join-Path $TestDrive 'xlsx'
    New-Item -ItemType Directory -Path $xlsx -Force | Out-Null
}

Describe 'Cell references' {
    It 'converts column letters to a zero-based index' {
        ConvertFrom-DmfCellReference -Reference 'A1'    | Should -Be 0
        ConvertFrom-DmfCellReference -Reference 'Z9'    | Should -Be 25
        ConvertFrom-DmfCellReference -Reference 'AA1'   | Should -Be 26
        ConvertFrom-DmfCellReference -Reference 'az12'  | Should -Be 51
        ConvertFrom-DmfCellReference -Reference '$B$3'  | Should -Be 1
        ConvertFrom-DmfCellReference -Reference 'XFD1'  | Should -Be 16383
    }
    It 'returns -1 for an empty or unparsable reference' {
        ConvertFrom-DmfCellReference -Reference ''      | Should -Be -1
        ConvertFrom-DmfCellReference -Reference '12'    | Should -Be -1
        ConvertFrom-DmfCellReference -Reference 'A-1'   | Should -Be -1
    }
    It 'converts an index back to letters' {
        ConvertTo-DmfColumnLetter -Index 0   | Should -Be 'A'
        ConvertTo-DmfColumnLetter -Index 25  | Should -Be 'Z'
        ConvertTo-DmfColumnLetter -Index 26  | Should -Be 'AA'
        ConvertTo-DmfColumnLetter -Index 701 | Should -Be 'ZZ'
        ConvertTo-DmfColumnLetter -Index 702 | Should -Be 'AAA'
    }
}

Describe 'Read-DmfXlsxTable: inline strings (the D365 export shape)' {
    BeforeAll {
        $rows = @(
            , @('CODE', 'NAME', 'RATE', 'SYMBOL')
            , @('EUR', 'Euro', '.010000', $null)          # no D cell: a gap at the end
            , @('XTS', $null, '1', 'T')                    # no B cell: a gap in the middle
            , @('AMP', 'Fish & <chips>', ' 2 ', '"q"')     # escaped markup, spaces kept
        )
        $path = New-TestXlsx -Path (Join-Path $xlsx 'inline.xlsx') -SheetName 'Codes' -SheetData (ConvertTo-TestSheetData -Rows $rows)
        $t = Read-DmfXlsxTable -Path $path
    }
    It 'takes the column names from row 1' {
        $t.Columns -join ',' | Should -Be 'CODE,NAME,RATE,SYMBOL'
        $t.SheetName | Should -Be 'Codes'
    }
    It 'reads every data row with every column present, as strings' {
        $t.RowCount | Should -Be 3
        @($t.Records).Count | Should -Be 3
        foreach ($r in $t.Records) { @($r.PSObject.Properties).Count | Should -Be 4 }
        $t.Records[0].RATE | Should -BeOfType [string]
        $t.Records[0].RATE | Should -Be '.010000'
    }
    It 'puts cells after a gap in the right column and fills the gap with empty text' {
        $t.Records[0].SYMBOL | Should -Be ''
        $t.Records[1].NAME   | Should -Be ''
        $t.Records[1].RATE   | Should -Be '1'
        $t.Records[1].SYMBOL | Should -Be 'T'
    }
    It 'decodes markup and keeps the text exactly' {
        $t.Records[2].NAME   | Should -Be 'Fish & <chips>'
        $t.Records[2].RATE   | Should -Be ' 2 '
        $t.Records[2].SYMBOL | Should -Be '"q"'
    }
    It 'raises no warnings' { @($t.Warnings).Count | Should -Be 0 }
}

Describe 'Read-DmfXlsxTable: shared strings, rich text and other cell types' {
    BeforeAll {
        # 0 ID, 1 TEXT, 2 NUM, 3 FLAG, 4 OTHER, 5 'plain', 6 rich 'Bold' + 'Face' + phonetic run, 7 ' padded '
        $si = '<si><t>ID</t></si><si><t>TEXT</t></si><si><t>NUM</t></si><si><t>FLAG</t></si><si><t>OTHER</t></si>' +
              '<si><t>plain</t></si>' +
              '<si><r><rPr><b/></rPr><t>Bold</t></r><r><t xml:space="preserve">Face</t></r><rPh sb="0" eb="1"><t>IGNORED</t></rPh></si>' +
              '<si><t xml:space="preserve"> padded </t></si>'
        $sheet = '<sheetData>' +
            '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c><c r="D1" t="s"><v>3</v></c><c r="E1" t="s"><v>4</v></c></row>' +
            '<row r="2"><c r="A2" t="s"><v>5</v></c><c r="B2" t="s"><v>6</v></c><c r="C2"><v>1.5E-2</v></c><c r="D2" t="b"><v>1</v></c><c r="E2" t="e"><v>#N/A</v></c></row>' +
            '<row r="3"><c r="A3" t="inlineStr"><is><r><t>Rich</t></r><r><rPr><i/></rPr><t xml:space="preserve"> inline</t></r></is></c><c r="B3" t="s"><v>7</v></c><c r="C3" t="n"><v>0010</v></c><c r="D3" t="b"><v>0</v></c><c r="E3" t="str"><v>formula text</v></c></row>' +
            '<row r="4"><c r="A4" t="inlineStr"><is><t>no-ref</t></is></c><c t="inlineStr"><is><t>next</t></is></c><c r="E4" t="d"><v>2026-12-01T00:00:00</v></c></row>' +
            '<row><c r="A5" t="inlineStr"><is><t>row-without-r</t></is></c><c r="C5"/></row>' +
            '</sheetData>'
        $path = New-TestXlsx -Path (Join-Path $xlsx 'shared.xlsx') -SheetData $sheet -SharedStringsXml $si
        $t = Read-DmfXlsxTable -Path $path
    }
    It 'resolves shared strings, including the header row' {
        $t.Columns -join ',' | Should -Be 'ID,TEXT,NUM,FLAG,OTHER'
        $t.Records[0].ID | Should -Be 'plain'
    }
    It 'joins rich-text runs and skips phonetic runs' {
        $t.Records[0].TEXT | Should -Be 'BoldFace'
        $t.Records[1].ID   | Should -Be 'Rich inline'
    }
    It 'keeps significant whitespace' { $t.Records[1].TEXT | Should -Be ' padded ' }
    It 'keeps numbers as their raw text' {
        $t.Records[0].NUM | Should -Be '1.5E-2'
        $t.Records[1].NUM | Should -Be '0010'
    }
    It 'reads booleans as true/false and error and formula cells as stored' {
        $t.Records[0].FLAG  | Should -Be 'true'
        $t.Records[1].FLAG  | Should -Be 'false'
        $t.Records[0].OTHER | Should -Be '#N/A'
        $t.Records[1].OTHER | Should -Be 'formula text'
        $t.Records[2].OTHER | Should -Be '2026-12-01T00:00:00'
    }
    It 'gives a cell without a reference the next column' {
        $t.Records[2].ID   | Should -Be 'no-ref'
        $t.Records[2].TEXT | Should -Be 'next'
    }
    It 'numbers a row without a reference after the previous row' {
        $t.RowCount | Should -Be 4
        $t.Records[3].ID  | Should -Be 'row-without-r'
        $t.Records[3].NUM | Should -Be ''
    }
    It 'throws on a shared-string index that does not exist' {
        $bad = New-TestXlsx -Path (Join-Path $xlsx 'bad-shared.xlsx') -SheetData '<sheetData><row r="1"><c r="A1" t="s"><v>9</v></c></row></sheetData>' -SharedStringsXml '<si><t>only</t></si>'
        { Read-DmfXlsxTable -Path $bad } | Should -Throw '*shared string*'
    }
}

Describe 'Read-DmfXlsxTable: empty and irregular sheets' {
    It 'returns no columns and no records for an empty sheet' {
        $p = New-TestXlsx -Path (Join-Path $xlsx 'empty.xlsx') -SheetData '<sheetData/>'
        $t = Read-DmfXlsxTable -Path $p
        @($t.Columns).Count | Should -Be 0
        @($t.Records).Count | Should -Be 0
        $t.RowCount | Should -Be 0
    }
    It 'returns the columns and no records for a header-only sheet' {
        $p = New-TestXlsx -Path (Join-Path $xlsx 'header-only.xlsx') -SheetData (ConvertTo-TestSheetData -Rows @(, @('A_COL', 'B_COL')))
        $t = Read-DmfXlsxTable -Path $p
        $t.Columns -join ',' | Should -Be 'A_COL,B_COL'
        @($t.Records).Count | Should -Be 0
    }
    It 'skips blank rows, renames a duplicate header and ignores values without a header' {
        $rows = @(
            , @('KEY', 'VAL', 'key', '')
            , @('', '', '', '')
            , @('k1', 'v1', 'dup', 'orphan')
        )
        $p = New-TestXlsx -Path (Join-Path $xlsx 'irregular.xlsx') -SheetData (ConvertTo-TestSheetData -Rows $rows)
        $t = Read-DmfXlsxTable -Path $p
        $t.Columns -join ',' | Should -Be 'KEY,VAL,key_2'
        $t.RowCount | Should -Be 1
        $t.Records[0].key_2 | Should -Be 'dup'
        @($t.Warnings).Count | Should -Be 2
        ($t.Warnings -join ' ') | Should -BeLike '*Duplicate column header*'
        ($t.Warnings -join ' ') | Should -BeLike '*1 value(s) in columns without a header*'
    }
}

Describe 'Read-DmfXlsxTable: sheet selection' {
    BeforeAll {
        $path = New-TestXlsx -Path (Join-Path $xlsx 'two-sheets.xlsx') -SheetName 'Customer groups' -ExtraSheetNames @('Notes') `
            -SheetData (ConvertTo-TestSheetData -Rows @(@('GROUPID'), @('G1')))
    }
    It 'lists the sheets in workbook order' {
        (Get-DmfXlsxSheetNames -Path $path) -join '|' | Should -Be 'Notes|Customer groups'
    }
    It 'matches the manifest sheet name (trailing $, underscores for spaces, any case)' {
        $t = Read-DmfXlsxTable -Path $path -SheetName 'CUSTOMER_GROUPS$'
        $t.SheetName | Should -Be 'Customer groups'
        $t.Records[0].GROUPID | Should -Be 'G1'
    }
    It 'falls back to the first sheet when the name does not match' {
        $t = Read-DmfXlsxTable -Path $path -SheetName 'Something_else$'
        $t.SheetName | Should -Be 'Notes'
        $t.Columns -join ',' | Should -Be 'WRONG'
    }
    It 'throws a clear error for a file that is not a workbook' {
        $p = Join-Path $xlsx 'not-a-zip.xlsx'
        Set-Content -LiteralPath $p -Value 'plain text' -Encoding ASCII
        { Read-DmfXlsxTable -Path $p } | Should -Throw '*not a readable .xlsx*'
    }
}
