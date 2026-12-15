#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }
<#
    Unit tests for lib/DmfCompare.ps1: value normalisation, record
    classification on in-memory records, and a folder comparison over the
    fixture snapshots in tests/fixtures/data.
#>
Set-StrictMode -Version Latest

BeforeAll {
    $repoRoot = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
    $libPath  = Join-Path $repoRoot 'lib'
    . (Join-Path $libPath 'DmfOutput.ps1')
    . (Join-Path $libPath 'DmfTemplate.ps1')
    . (Join-Path $libPath 'DmfPull.ps1')
    . (Join-Path $libPath 'DmfCompare.ps1')
    $Script:LineWidth = 80
    $Script:Version   = 'test'
    $fixtures = Join-Path $repoRoot 'tests\fixtures\data'
    $envA = Join-Path $fixtures 'env-a\USMF'
    $envB = Join-Path $fixtures 'env-b\USMF'
}

Describe 'ConvertTo-DmfComparableValue' {
    It 'treats null, empty and whitespace alike' {
        ConvertTo-DmfComparableValue -Value $null | Should -BeNullOrEmpty
        ConvertTo-DmfComparableValue -Value ''    | Should -BeNullOrEmpty
        ConvertTo-DmfComparableValue -Value '   ' | Should -BeNullOrEmpty
    }
    It 'normalises booleans and Yes/No' {
        ConvertTo-DmfComparableValue -Value $true  | Should -Be 'true'
        ConvertTo-DmfComparableValue -Value 'Yes'  | Should -Be 'true'
        ConvertTo-DmfComparableValue -Value 'NO'   | Should -Be 'false'
        ConvertTo-DmfComparableValue -Value 'False'| Should -Be 'false'
    }
    It 'normalises numbers but keeps integer-looking codes verbatim' {
        ConvertTo-DmfComparableValue -Value 1.0    | Should -Be '1'
        ConvertTo-DmfComparableValue -Value '1.50' | Should -Be '1.5'
        ConvertTo-DmfComparableValue -Value 0.010  | Should -Be (ConvertTo-DmfComparableValue -Value '0.01')
        ConvertTo-DmfComparableValue -Value '0010' | Should -Be '0010'
        ConvertTo-DmfComparableValue -Value 10     | Should -Be '10'
        ConvertTo-DmfComparableValue -Value '1E3'  | Should -Be '1000'
    }
    It 'normalises ISO dates across offsets and maps the 1900 sentinel to null' {
        $a = ConvertTo-DmfComparableValue -Value '2026-01-01T00:00:00Z'
        $b = ConvertTo-DmfComparableValue -Value '2026-01-01T00:00:00.0000000+00:00'
        $c = ConvertTo-DmfComparableValue -Value ([DateTime]::new(2026, 1, 1, 0, 0, 0, [System.DateTimeKind]::Utc))
        $a | Should -Be $b
        $a | Should -Be $c
        ConvertTo-DmfComparableValue -Value '1900-01-01T00:00:00Z' | Should -BeNullOrEmpty
        ConvertTo-DmfComparableValue -Value ([DateTime]::new(1900, 1, 1, 0, 0, 0, [System.DateTimeKind]::Utc)) | Should -BeNullOrEmpty
    }
    It 'trims strings but keeps case' {
        ConvertTo-DmfComparableValue -Value ' Wholesale ' | Should -BeExactly 'Wholesale'
        ConvertTo-DmfComparableValue -Value 'wholesale'   | Should -Not -BeExactly 'Wholesale'
    }
    It 'compares raw text with -Strict' {
        ConvertTo-DmfComparableValue -Value '1.50' -Strict | Should -Be '1.50'
        ConvertTo-DmfComparableValue -Value 'Yes'  -Strict | Should -Be 'Yes'
        ConvertTo-DmfComparableValue -Value ' x '  -Strict | Should -Be ' x '
    }
    It 'serialises nested values' {
        ConvertTo-DmfComparableValue -Value @(1, 2) | Should -Be '[1,2]'
    }
}

Describe 'Compare-DmfEntityRecords single record per company' {
    It 'pairs the one record on each side and reports field changes' {
        $a = @([pscustomobject]@{ ACCRUALBASIS = 'Daily'; MAXHOURS = '8' })
        $b = @([pscustomobject]@{ ACCRUALBASIS = 'Weekly'; MAXHOURS = '8' })
        $r = Compare-DmfEntityRecords -Reference $a -Difference $b -KeyFields @() -SingleRecordCompany 'USMF'
        $r.Keyless      | Should -BeFalse
        $r.SingleRecord | Should -BeTrue
        $r.Added.Count  | Should -Be 0
        $r.Removed.Count | Should -Be 0
        $r.Changed.Count | Should -Be 1
        $r.Changed[0].KeyValues.dataAreaId | Should -Be 'USMF'
        $r.Changed[0].Fields.Count          | Should -Be 1
        $r.Changed[0].Fields[0].Field       | Should -Be 'ACCRUALBASIS'
    }
    It 'reports the record as added or removed when one side has none' {
        $a = @([pscustomobject]@{ ACCRUALBASIS = 'Daily' })
        $r = Compare-DmfEntityRecords -Reference @() -Difference $a -KeyFields @() -SingleRecordCompany 'USMF'
        $r.Added.Count | Should -Be 1
        (Compare-DmfEntityRecords -Reference $a -Difference @() -KeyFields @() -SingleRecordCompany 'USMF').Removed.Count | Should -Be 1
    }
    It 'stays keyless when a side holds more than one record' {
        $a = @([pscustomobject]@{ X = '1' }, [pscustomobject]@{ X = '2' })
        $b = @([pscustomobject]@{ X = '1' })
        $r = Compare-DmfEntityRecords -Reference $a -Difference $b -KeyFields @() -SingleRecordCompany 'USMF'
        $r.Keyless      | Should -BeTrue
        $r.SingleRecord | Should -BeFalse
    }
}

Describe 'Compare-DmfEntityRecords' {
    BeforeAll {
        $ref = @(
            [pscustomobject]@{ '@odata.etag' = 'a'; Code = 'A'; Name = 'Alpha'; Qty = 1;   ModifiedDateTime = '2026-01-01T00:00:00Z' }
            [pscustomobject]@{ '@odata.etag' = 'b'; Code = 'B'; Name = 'Beta';  Qty = 2.5; ModifiedDateTime = '2026-01-01T00:00:00Z' }
            [pscustomobject]@{ '@odata.etag' = 'c'; Code = 'C'; Name = 'Gone';  Qty = 3;   ModifiedDateTime = '2026-01-01T00:00:00Z' }
        )
        $dif = @(
            [pscustomobject]@{ '@odata.etag' = 'x'; Code = 'A'; Name = 'Alpha!'; Qty = '1.0'; ModifiedDateTime = '2026-06-01T00:00:00Z'; Extra = 'new' }
            [pscustomobject]@{ '@odata.etag' = 'y'; Code = 'B'; Name = 'Beta';   Qty = '2.50'; ModifiedDateTime = '2026-06-01T00:00:00Z'; Extra = 'new' }
            [pscustomobject]@{ '@odata.etag' = 'z'; Code = 'D'; Name = 'Delta';  Qty = 4;     ModifiedDateTime = '2026-06-01T00:00:00Z'; Extra = 'new' }
        )
    }

    It 'classifies added, removed, changed and unchanged with default ignores' {
        $r = Compare-DmfEntityRecords -Reference $ref -Difference $dif -KeyFields @('Code')
        $r.Keyless               | Should -BeFalse
        $r.Added.Count           | Should -Be 1
        $r.Added[0].Code         | Should -Be 'D'
        $r.Removed.Count         | Should -Be 1
        $r.Removed[0].Code       | Should -Be 'C'
        $r.Changed.Count         | Should -Be 1
        $r.Changed[0].KeyValues.Code | Should -Be 'A'
        $r.Changed[0].Fields.Count   | Should -Be 1
        $r.Changed[0].Fields[0].Field           | Should -Be 'Name'
        $r.Changed[0].Fields[0].ReferenceValue  | Should -Be 'Alpha'
        $r.Changed[0].Fields[0].DifferenceValue | Should -Be 'Alpha!'
        $r.UnchangedCount        | Should -Be 1
        $r.SchemaDrift.DifferenceOnly | Should -Be @('Extra')
        $r.SchemaDrift.ReferenceOnly.Count | Should -Be 0
        $r.IgnoredFields | Should -Contain '@odata.etag'
        $r.IgnoredFields | Should -Contain 'ModifiedDateTime'
    }

    It 'reports every field with -Strict and no ignores' {
        $r = Compare-DmfEntityRecords -Reference $ref -Difference $dif -KeyFields @('Code') -IgnorePatterns @() -Strict
        $a = $r.Changed | Where-Object { $_.KeyValues.Code -eq 'A' }
        @($a.Fields | ForEach-Object Field) | Should -Contain 'Qty'
        @($a.Fields | ForEach-Object Field) | Should -Contain '@odata.etag'
        @($a.Fields | ForEach-Object Field) | Should -Contain 'ModifiedDateTime'
        $b = $r.Changed | Where-Object { $_.KeyValues.Code -eq 'B' }
        @($b.Fields | ForEach-Object Field) | Should -Contain 'Qty'      # 2.5 vs '2.50' differ only in strict mode
    }

    It 'falls back to a keyless comparison and finds duplicate keys' {
        $r = Compare-DmfEntityRecords -Reference $ref -Difference $dif -KeyFields @() -IgnorePatterns @('@odata.etag', 'ModifiedDateTime', 'Extra')
        $r.Keyless          | Should -BeTrue
        $r.KeyFields        | Should -Be @('Code', 'Name', 'Qty')
        $r.Changed.Count    | Should -Be 0
        $r.Removed.Count    | Should -Be 2        # A (name changed) and C
        $r.Added.Count      | Should -Be 2        # A' and D
        $r.UnchangedCount   | Should -Be 1        # B

        $dup = Compare-DmfEntityRecords -Reference @($ref + $ref[0]) -Difference $dif -KeyFields @('Code')
        $dup.KeyCollisions.Reference.Count | Should -Be 1
        $dup.ReferenceCount | Should -Be 4
    }

    It 'drops an ignored field from the key' {
        $a = @([pscustomobject]@{ dataAreaId = 'usmf'; Id = '10'; Description = 'x' })
        $b = @([pscustomobject]@{ dataAreaId = 'dat';  Id = '10'; Description = 'y' })
        $r = Compare-DmfEntityRecords -Reference $a -Difference $b -KeyFields @('dataAreaId', 'Id') -IgnorePatterns @('dataAreaId')
        $r.KeyFields       | Should -Be @('Id')
        $r.Changed.Count   | Should -Be 1
        $r.Changed[0].Fields[0].Field | Should -Be 'Description'
    }

    It 'handles empty sides' {
        $r = Compare-DmfEntityRecords -Reference @() -Difference $dif -KeyFields @('Code')
        $r.Added.Count | Should -Be 3
        $r.Removed.Count | Should -Be 0
        $r2 = Compare-DmfEntityRecords -Reference @() -Difference @() -KeyFields @('Code')
        $r2.UnchangedCount | Should -Be 0
    }
}

Describe 'Compare-DmfSnapshotFolders (fixtures)' {
    BeforeEach { Mock Write-Warn {} }

    It 'compares the two fixture folders entity by entity' {
        $c = Compare-DmfSnapshotFolders -ReferencePath $envA -DifferencePath $envB
        $c.Entities.Count | Should -Be 4
        $by = @{}; foreach ($e in $c.Entities) { $by[$e.Entity] = $e }

        $cur = $by['Currencies']
        $cur.Status               | Should -Be 'Compared'
        $cur.Result.Added.Count   | Should -Be 1     # USD
        $cur.Result.Removed.Count | Should -Be 1     # OLD
        $cur.Result.Changed.Count | Should -Be 1     # AED name; EUR equal after normalisation (0.010, true/Yes, trimmed)
        $cur.Result.Changed[0].Fields.Count | Should -Be 1
        $cur.Result.Changed[0].Fields[0].Field | Should -Be 'Name'
        $cur.Result.SchemaDrift.DifferenceOnly | Should -Be @('Symbol')

        $cg = $by['Customer groups']
        $cg.Result.Changed.Count   | Should -Be 0   # 'usmf' vs 'USMF' key, ' Wholesale ' vs 'Wholesale'
        $cg.Result.UnchangedCount  | Should -Be 2

        $by['Units'].Status  | Should -Be 'OnlyInReference'
        $by['Units'].Reason  | Should -BeLike 'Failed*HTTP 500*'
        $by['Sites'].Status  | Should -Be 'OnlyInDifference'
        $by['Sites'].Reason  | Should -BeLike 'NotPublic*'
    }

    It 'filters entities by wildcard and honours -KeyOverride' {
        $c = Compare-DmfSnapshotFolders -ReferencePath $envA -DifferencePath $envB -Entity 'Cust*'
        $c.Entities.Count | Should -Be 1
        $c.Entities[0].Entity | Should -Be 'Customer groups'

        $k = Compare-DmfSnapshotFolders -ReferencePath $envA -DifferencePath $envB -Entity 'Currencies' -KeyOverride @{ 'Currencies' = @('Name') }
        $k.Entities[0].Result.KeyFields | Should -Be @('Name')
        $k.Entities[0].Result.Added.Count | Should -Be 2   # renamed AED + USD
    }

    It 'filters by template (package) using either side''s pull index' {
        $c = Compare-DmfSnapshotFolders -ReferencePath $envA -DifferencePath $envB -Template '010*'
        @($c.Entities | ForEach-Object Entity) | Should -Be @('Currencies', 'Customer groups')
        $c.TemplateFilter | Should -Be @('010*')

        $g = Compare-DmfSnapshotFolders -ReferencePath $envA -DifferencePath $envB -Template '020 - GL Shared', '300 - Inventory'
        @($g.Entities | ForEach-Object Entity) | Should -Be @('Currencies', 'Sites', 'Units')
    }

    It 'rolls results up per template' {
        $c = Compare-DmfSnapshotFolders -ReferencePath $envA -DifferencePath $envB
        $by = @{}; foreach ($t in $c.Templates) { $by[$t.Template] = $t }
        @($c.Templates | ForEach-Object Template) | Should -Be @('010 - System Setup', '020 - GL Shared', '300 - Inventory')

        $t010 = $by['010 - System Setup']
        $t010.Entities     | Should -Be @('Currencies', 'Customer groups')
        $t010.Compared     | Should -Be 2
        $t010.Identical    | Should -Be 1
        $t010.WithChanges  | Should -Be 1
        $t010.Added        | Should -Be 1
        $t010.Removed      | Should -Be 1
        $t010.Changed      | Should -Be 1
        $t010.InReferenceIndex  | Should -BeTrue
        $t010.InDifferenceIndex | Should -BeTrue

        $t020 = $by['020 - GL Shared']
        $t020.Entities        | Should -Be @('Currencies', 'Units')
        $t020.OnlyInReference | Should -Be 1        # Units failed on the Difference side
        $t020.WithChanges     | Should -Be 1        # Currencies is shared with 010

        $t300 = $by['300 - Inventory']
        $t300.OnlyInDifference | Should -Be 1       # Sites not public on the Reference side
        $t300.Compared         | Should -Be 0
    }

    It 'is empty when a folder is compared with itself' {
        $c = Compare-DmfSnapshotFolders -ReferencePath $envA -DifferencePath $envA
        $sites = @($c.Entities | Where-Object Entity -eq 'Sites')      # NotPublic there, so nothing to compare
        $sites.Count       | Should -Be 1
        $sites[0].Status   | Should -Be 'NotPulled'
        $sites[0].Expected | Should -BeTrue
        foreach ($e in @($c.Entities | Where-Object Entity -ne 'Sites')) {
            $e.Status | Should -Be 'Compared'
            $e.Result.Added.Count + $e.Result.Removed.Count + $e.Result.Changed.Count | Should -Be 0
        }
    }

    It 'flattens findings for CSV' {
        $c = Compare-DmfSnapshotFolders -ReferencePath $envA -DifferencePath $envB
        $f = @(ConvertTo-DmfCompareFindings -Comparison $c)
        @($f | Where-Object ChangeType -eq 'Changed').Count               | Should -Be 1
        @($f | Where-Object ChangeType -eq 'Added').Count                 | Should -Be 1
        @($f | Where-Object ChangeType -eq 'Removed').Count               | Should -Be 1
        @($f | Where-Object ChangeType -eq 'SchemaDrift').Count           | Should -Be 1
        @($f | Where-Object ChangeType -eq 'EntityOnlyInReference').Count | Should -Be 1
        @($f | Where-Object ChangeType -eq 'EntityOnlyInDifference').Count| Should -Be 1
        ($f | Where-Object ChangeType -eq 'Changed').Key   | Should -Be 'CurrencyCode=AED'
        ($f | Where-Object ChangeType -eq 'Removed').Record.CurrencyCode | Should -Be 'OLD'
    }
}

Describe 'Select-DmfCompanyRecords' {
    BeforeAll {
        $recs = @(
            [pscustomobject]@{ dataAreaId = '1010'; Id = 'a' },
            [pscustomobject]@{ dataAreaId = 'cana'; Id = 'b' },
            [pscustomobject]@{ SCOPETYPE = 'DataArea'; SCOPEVALUE = '1020'; Id = 'c' },
            [pscustomobject]@{ SCOPETYPE = 'DataArea'; SCOPEVALUE = '3000'; Id = 'd' },
            [pscustomobject]@{ SCOPETYPE = 'DataArea'; SCOPEVALUE = ''; Id = 'e' },
            [pscustomobject]@{ SCOPETYPE = 'DataAreaFiscalCalender'; SCOPEVALUE = ''; Id = 'f' },
            [pscustomobject]@{ CurrencyCode = 'USD'; Id = 'g' }
        )
    }
    It 'keeps the named companies, without regard to case, and every shared record' {
        $kept = @(Select-DmfCompanyRecords -Records $recs -Company '1010', '1020' | ForEach-Object { $_.Id })
        ($kept -join ',') | Should -Be 'a,c,e,f,g'
        @(Select-DmfCompanyRecords -Records $recs -Company 'CANA' | ForEach-Object { $_.Id }) -contains 'b' | Should -BeTrue
    }
    It 'returns an empty array for no records' {
        (Select-DmfCompanyRecords -Records @() -Company '1010').Count | Should -Be 0
    }
}

Describe 'Compare-DmfSnapshotFolders -Company' {
    BeforeAll {
        function New-Snap([string]$Folder, [object[]]$Records) {
            New-Item -ItemType Directory -Force -Path $Folder | Out-Null
            $env = [ordered]@{
                schemaVersion = 1; entity = 'Number sequence code'; legalEntity = '1010'; companySpecific = $false
                keyFields = @('NUMBERSEQUENCECODE', 'SCOPETYPE', 'SCOPEVALUE'); pulledAt = '2026-12-01T00:00:00Z'
                recordCount = $Records.Count; truncated = $false; fields = @('NUMBERSEQUENCECODE', 'SCOPETYPE', 'SCOPEVALUE', 'FORMAT')
                records = $Records
            }
            [System.IO.File]::WriteAllText((Join-Path $Folder 'Number sequence code.json'), ($env | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding($false)))
        }
        $ref  = Join-Path $TestDrive 'ref'; $diff = Join-Path $TestDrive 'diff'
        New-Snap $ref  @(
            [pscustomobject]@{ NUMBERSEQUENCECODE = 'A'; SCOPETYPE = 'DataArea'; SCOPEVALUE = '1010'; FORMAT = '#' },
            [pscustomobject]@{ NUMBERSEQUENCECODE = 'B'; SCOPETYPE = 'DataArea'; SCOPEVALUE = 'CANA'; FORMAT = '#' })
        New-Snap $diff @(
            [pscustomobject]@{ NUMBERSEQUENCECODE = 'A'; SCOPETYPE = 'DataArea'; SCOPEVALUE = '1010'; FORMAT = '##' },
            [pscustomobject]@{ NUMBERSEQUENCECODE = 'B'; SCOPETYPE = 'DataArea'; SCOPEVALUE = 'CANA'; FORMAT = '###' },
            [pscustomobject]@{ NUMBERSEQUENCECODE = 'C'; SCOPETYPE = 'DataArea'; SCOPEVALUE = '3000'; FORMAT = '#' })
    }
    It 'compares only the named companies and records the filter' {
        $all = Compare-DmfSnapshotFolders -ReferencePath $ref -DifferencePath $diff
        $one = Compare-DmfSnapshotFolders -ReferencePath $ref -DifferencePath $diff -Company '1010'
        $ra = $all.Entities[0].Result; $r1 = $one.Entities[0].Result
        @($ra.Changed).Count | Should -Be 2
        @($ra.Added).Count   | Should -Be 1
        @($r1.Changed).Count | Should -Be 1
        @($r1.Added).Count   | Should -Be 0
        @($one.CompanyFilter) | Should -Be @('1010')
    }
}

Describe 'Compare-DmfEntityRecords with duplicate keys' {
    BeforeAll {
        function New-Rec($K, $N, $V) { [pscustomobject]@{ Key = $K; Name = $N; Value = $V } }
        $r1 = New-Rec 'A' 'one' 1; $r2 = New-Rec 'A' 'two' 2; $r3 = New-Rec 'A' 'three' 3
    }
    It 'finds no difference when the same records come in another order' {
        $r = Compare-DmfEntityRecords -Reference @($r1, $r2, $r3) -Difference @($r3, $r1, $r2) -KeyFields @('Key')
        $r.Added.Count + $r.Removed.Count + $r.Changed.Count | Should -Be 0
        $r.UnchangedCount | Should -Be 3
        $r.KeyCollisions.Reference.Count  | Should -Be 2
        $r.KeyCollisions.Difference.Count | Should -Be 2
    }
    It 'reports a record that only one side has under a shared key' {
        $add = Compare-DmfEntityRecords -Reference @($r1) -Difference @($r1, $r2) -KeyFields @('Key')
        $add.Added.Count | Should -Be 1
        $add.Added[0].Name | Should -Be 'two'
        $add.Removed.Count + $add.Changed.Count | Should -Be 0

        $rem = Compare-DmfEntityRecords -Reference @($r3, $r1) -Difference @($r1) -KeyFields @('Key')
        $rem.Removed.Count | Should -Be 1
        $rem.Removed[0].Name | Should -Be 'three'
        $rem.Added.Count + $rem.Changed.Count | Should -Be 0
    }
    It 'never pairs records the key cannot tell apart, in any order' {
        $twoB = New-Rec 'A' 'two' 22
        foreach ($d in @(@($r1, $twoB), @($twoB, $r1))) {
            $r = Compare-DmfEntityRecords -Reference @($r3, $r2, $r1) -Difference $d -KeyFields @('Key')
            $r.UnchangedCount | Should -Be 1
            $r.Changed.Count  | Should -Be 0
            @($r.Removed | ForEach-Object Name | Sort-Object) | Should -Be @('three', 'two')
            @($r.Added | ForEach-Object Value) | Should -Be @(22)
        }
        # one record per side is not a duplicate: still a field change
        (Compare-DmfEntityRecords -Reference @($r2) -Difference @($twoB) -KeyFields @('Key')).Changed.Count | Should -Be 1
    }
    It 'ignores ignored fields and normalises values when matching' {
        $a = @([pscustomobject]@{ Key = 'A'; Qty = 1.5; RecId = 1 }, [pscustomobject]@{ Key = 'A'; Qty = 2; RecId = 2 })
        $b = @([pscustomobject]@{ Key = 'A'; Qty = '2.0'; RecId = 9 }, [pscustomobject]@{ Key = 'A'; Qty = '1.50'; RecId = 8 })
        $r = Compare-DmfEntityRecords -Reference $a -Difference $b -KeyFields @('Key')
        $r.UnchangedCount | Should -Be 2
        $s = Compare-DmfEntityRecords -Reference $a -Difference $b -KeyFields @('Key') -Strict
        $s.UnchangedCount | Should -Be 0
        $s.Added.Count    | Should -Be 2
        $s.Removed.Count  | Should -Be 2
    }
    It 'counts the copies of a record in a keyless comparison' {
        $r = Compare-DmfEntityRecords -Reference @($r1, $r1, $r1, $r2) -Difference @($r1, $r2, $r2) -KeyFields @()
        $r.Keyless        | Should -BeTrue
        $r.UnchangedCount | Should -Be 2
        $r.Removed.Count  | Should -Be 2
        $r.Added.Count    | Should -Be 1
    }
    It 'accounts for every record' {
        $a = @(1..30 | ForEach-Object { New-Rec "K$($_ % 4)" "n$($_ % 7)" $_ })
        $b = @(12..50 | ForEach-Object { New-Rec "K$($_ % 4)" "n$($_ % 5)" $_ })
        $r = Compare-DmfEntityRecords -Reference $a -Difference $b -KeyFields @('Key')
        $r.UnchangedCount + $r.Changed.Count + $r.Removed.Count | Should -Be 30
        $r.UnchangedCount + $r.Changed.Count + $r.Added.Count   | Should -Be 39
    }
    It 'skips normalising equal values without changing the outcome' {
        $utc   = [DateTime]::new(2026, 1, 1, 12, 0, 0, [System.DateTimeKind]::Utc)
        $loose = [DateTime]::new(2026, 1, 1, 12, 0, 0, [System.DateTimeKind]::Unspecified)
        $a = [pscustomobject]@{ Key = 'A'; T = 'x'; N = 1;   B = $true; D = $utc;   E = $null; C = 'abc' }
        $b = [pscustomobject]@{ Key = 'A'; T = 'x'; N = 1.0; B = 'Yes'; D = $loose; E = '';    C = 'ABC' }
        $r = Compare-DmfEntityRecords -Reference @($a) -Difference @($b) -KeyFields @('Key')
        @($r.Changed[0].Fields | ForEach-Object Field) | Should -Be @('C')
    }
}

Describe 'Compare-DmfSnapshotFolders: entities pulled on neither side' {
    BeforeAll {
        function New-Side([string]$Name, [System.Collections.IDictionary]$Entries) {
            $folder = Join-Path $TestDrive $Name
            Copy-Item -LiteralPath $(if ($Name -eq 'a') { $envA } else { $envB }) -Destination $folder -Recurse
            $file = Join-Path $folder '_pull.json'
            $doc = Get-Content -LiteralPath $file -Raw | ConvertFrom-Json
            foreach ($k in $Entries.Keys) { $doc.entities | Add-Member -NotePropertyName $k -NotePropertyValue ([pscustomobject]$Entries[$k]) }
            [System.IO.File]::WriteAllText($file, ($doc | ConvertTo-Json -Depth 8))
            return $folder
        }
        $tpl = @('020 - GL Shared')
        $a = New-Side 'a' ([ordered]@{
            'Financial dimensions' = @{ status = 'Failed'; reason = 'HTTP 500: view'; templates = $tpl }
            'Catch weight'         = @{ status = 'Disabled'; reason = 'no tables'; templates = $tpl }
            'Both closed'          = @{ status = 'NotPublic'; reason = 'DataServiceEnabled=false'; templates = $tpl }
            'Lost file'            = @{ status = 'Pulled'; file = 'Lost file.json'; templates = $tpl }
        })
        $b = New-Side 'b' ([ordered]@{
            'Financial dimensions' = @{ status = 'Failed'; reason = 'HTTP 500: view'; templates = $tpl }
            'Catch weight'         = @{ status = 'Failed'; reason = 'HTTP 400'; templates = $tpl }
            'Both closed'          = @{ status = 'NotPublic'; reason = 'DataServiceEnabled=false'; templates = $tpl }
        })
    }
    BeforeEach { Mock Write-Warn {} }

    It 'lists them with the reason from each side' {
        $c = Compare-DmfSnapshotFolders -ReferencePath $a -DifferencePath $b
        $c.Entities.Count | Should -Be 8
        $by = @{}; foreach ($e in $c.Entities) { $by[$e.Entity] = $e }
        foreach ($n in 'Financial dimensions', 'Catch weight', 'Both closed', 'Lost file') { $by[$n].Status | Should -Be 'NotPulled' }
        $by['Catch weight'].Reason   | Should -Be 'Reference: Disabled -- no tables; Difference: Failed -- HTTP 400'
        $by['Catch weight'].Expected | Should -BeFalse
        $by['Both closed'].Expected  | Should -BeTrue
        $by['Lost file'].Reason      | Should -BeLike 'Reference: Pulled -- but its file is missing*; Difference: not in scope*'
        $by['Lost file'].Expected    | Should -BeFalse
        $by['Units'].Status          | Should -Be 'OnlyInReference'
    }
    It 'honours -Entity and -Template' {
        @((Compare-DmfSnapshotFolders -ReferencePath $a -DifferencePath $b -Entity 'Fin*').Entities | ForEach-Object Entity) | Should -Be @('Financial dimensions')
        @((Compare-DmfSnapshotFolders -ReferencePath $a -DifferencePath $b -Template '010*').Entities | ForEach-Object Entity) | Should -Be @('Currencies', 'Customer groups')
    }
    It 'counts them per template and emits one finding each' {
        $c = Compare-DmfSnapshotFolders -ReferencePath $a -DifferencePath $b
        $t = $c.Templates | Where-Object Template -eq '020 - GL Shared'
        $t.NotPulled   | Should -Be 4
        $t.EntityCount | Should -Be 6
        $t.Compared    | Should -Be 1
        @(ConvertTo-DmfCompareFindings -Comparison $c | Where-Object ChangeType -eq 'EntityNotPulled').Count | Should -Be 4
    }
    It 'shows them in the console summary, the HTML report, the JSON delta and the change list' {
        $script = Join-Path $repoRoot 'Compare-EnvironmentData.ps1'
        $html = Join-Path $TestDrive 'r.html'; $json = Join-Path $TestDrive 'r.json'; $cl = Join-Path $TestDrive 'cl.html'
        $out = & $script -ReferencePath $a -DifferencePath $b -HtmlPath $html -JsonPath $json -LogPath '' 6>&1 | Out-String -Width 400      # 5.1 wraps at the window width
        $out | Should -Match 'not pulled on either side: 4  \|  warnings: 4'      # three of these, plus Units failed on one side
        $text = [System.IO.File]::ReadAllText($html)
        $text | Should -Match "<tr class='r-err'><td>Financial dimensions</td><td>Neither</td><td>Reference: Failed"
        $text | Should -Match "<tr class='r-mute'><td>Both closed</td><td>Neither</td>"
        $delta = Get-Content -LiteralPath $json -Raw | ConvertFrom-Json
        $delta.entities.'Financial dimensions'.status | Should -Be 'NotPulled'
        $null = & $script -ReferencePath $a -DifferencePath $b -ReportStyle ChangeList -ListOnly 'Fin*' -HtmlPath $cl -LogPath '' -ResourcesPath $TestDrive 6>&1
        $list = [System.IO.File]::ReadAllText($cl)
        ([regex]::Matches($list, 'cl-notpulled"><td>Entity not pulled on either side')).Count | Should -Be 4
        $list | Should -Not -Match 'data-entity="Financial dimensions"'
    }
}

Describe 'Compare-DmfSnapshotFolders: files left by an earlier pull' {
    BeforeAll {
        function New-Pair([string]$Name, [string]$Status, [string]$EntryDate) {
            $root = Join-Path $TestDrive $Name
            New-Item -ItemType Directory -Path $root | Out-Null
            Copy-Item -LiteralPath $envA -Destination (Join-Path $root 'a') -Recurse
            Copy-Item -LiteralPath $envB -Destination (Join-Path $root 'b') -Recurse
            $file = Join-Path $root 'b\_pull.json'
            $doc = Get-Content -LiteralPath $file -Raw | ConvertFrom-Json
            $doc.entities.Currencies = [pscustomobject]@{ status = $Status; reason = 'HTTP 500: later'; file = 'Currencies.json'; pulledAt = $EntryDate; templates = @('010 - System Setup') }
            [System.IO.File]::WriteAllText($file, ($doc | ConvertTo-Json -Depth 8))
            return $root
        }
        $old = New-Pair 'old' 'Failed' '2030-01-01T00:00:00Z'
        $new = New-Pair 'new' 'Failed' '2020-01-01T00:00:00Z'
    }
    BeforeEach { Mock Write-Warn {} }

    It 'flags the side whose last pull failed and still compares it' {
        $c = Compare-DmfSnapshotFolders -ReferencePath (Join-Path $old 'a') -DifferencePath (Join-Path $old 'b')
        $cur = $c.Entities | Where-Object Entity -eq 'Currencies'
        $cur.Status          | Should -Be 'Compared'
        $cur.StaleReference  | Should -Be ''
        $cur.StaleDifference | Should -BeLike 'file from 20*UTC; the last pull ended as Failed -- HTTP 500: later'
        @($c.Entities | Where-Object { $_.StaleReference -or $_.StaleDifference }).Count | Should -Be 1
        $f = @(ConvertTo-DmfCompareFindings -Comparison $c | Where-Object ChangeType -eq 'StaleFile')
        $f.Count              | Should -Be 1
        $f[0].DifferenceValue | Should -BeLike '*Failed*'
    }
    It 'does not flag a file written after the failure, or a folder without an index' {
        $c = Compare-DmfSnapshotFolders -ReferencePath (Join-Path $new 'a') -DifferencePath (Join-Path $new 'b')
        @($c.Entities | Where-Object { $_.StaleReference -or $_.StaleDifference }).Count | Should -Be 0
        Remove-Item -LiteralPath (Join-Path $new 'b\_pull.json')
        $c = Compare-DmfSnapshotFolders -ReferencePath (Join-Path $new 'a') -DifferencePath (Join-Path $new 'b')
        @($c.Entities | Where-Object { $_.StaleReference -or $_.StaleDifference }).Count | Should -Be 0
    }
    It 'shows it in the console, the HTML report, the JSON delta and the change list' {
        $script = Join-Path $repoRoot 'Compare-EnvironmentData.ps1'
        $sides = @{ ReferencePath = (Join-Path $old 'a'); DifferencePath = (Join-Path $old 'b'); LogPath = '' }
        $html = Join-Path $TestDrive 's.html'; $json = Join-Path $TestDrive 's.json'; $cl = Join-Path $TestDrive 'scl.html'
        $out = & $script @sides -HtmlPath $html -JsonPath $json 6>&1 | Out-String -Width 400      # 5.1 wraps at the window width
        $out | Should -Match 'StaleFile\(Difference\)'
        $out | Should -Match 'out-of-date files: 1  \|  warnings: 2'
        $text = [System.IO.File]::ReadAllText($html)
        $text | Should -Match "<tr class='r-err'><td>Currencies</td><td>Both</td><td>out of date in Difference: file from"
        $text | Should -Match '1 entity\(ies\) were compared with a file from an earlier pull'
        (Get-Content -LiteralPath $json -Raw | ConvertFrom-Json).entities.Currencies.staleFile.difference | Should -BeLike '*Failed*'
        $null = & $script @sides -ReportStyle ChangeList -HtmlPath $cl -ResourcesPath $TestDrive 6>&1
        [System.IO.File]::ReadAllText($cl) | Should -Match 'cl-stale"><td>Out-of-date file</td><td>Currencies</td><td>difference \(folder 2\): file from'
    }
}
