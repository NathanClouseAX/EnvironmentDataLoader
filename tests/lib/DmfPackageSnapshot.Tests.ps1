#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }
<#
    Unit and end-to-end tests for lib/DmfPackageSnapshot.ps1 and
    ConvertFrom-DmfPackage.ps1: expanded DMF packages -> snapshot folders ->
    Compare-DmfSnapshotFolders.  Packages, resources and values are built from
    code into $TestDrive and are made up.
#>
Set-StrictMode -Version Latest

BeforeAll {
    $repoRoot = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
    $libPath  = Join-Path $repoRoot 'lib'
    . (Join-Path $libPath 'DmfOutput.ps1')
    . (Join-Path $libPath 'DmfTemplate.ps1')
    . (Join-Path $libPath 'DmfPull.ps1')
    . (Join-Path $libPath 'DmfMetadata.ps1')
    . (Join-Path $libPath 'DmfEntityCatalog.ps1')
    . (Join-Path $libPath 'DmfXlsx.ps1')
    . (Join-Path $libPath 'DmfPackageSnapshot.ps1')
    . (Join-Path $libPath 'DmfProject.ps1')
    . (Join-Path $libPath 'DmfCompare.ps1')
    . (Join-Path $repoRoot 'tests\fixtures\packages\New-TestPackage.ps1')
    $Script:LineWidth = 80
    $Script:Version   = 'test'
    $scriptPath = Join-Path $repoRoot 'ConvertFrom-DmfPackage.ps1'

    function Write-TestJson { param([string]$Path, $Object) [System.IO.File]::WriteAllText($Path, ($Object | ConvertTo-Json -Depth 10), (New-Object System.Text.UTF8Encoding($false))) }
    function Read-TestJson  { param([string]$Path) Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json }

    # -- resources: entity map, a tiny catalog, two templates with template.json --
    $resources = Join-Path $TestDrive 'resources'
    New-Item -ItemType Directory -Path $resources -Force | Out-Null
    Write-TestJson (Join-Path $resources 'entity-map.json') ([ordered]@{
        schemaVersion = 1
        entities = [ordered]@{
            'Currencies'      = [ordered]@{ targetEntity = 'CurrencyEntity'; companySpecific = $false; keyFields = @('CurrencyCode') }
            'Customer groups' = [ordered]@{ targetEntity = 'CustCustomerGroupEntity'; companySpecific = $true; keyFields = @('dataAreaId', 'CustomerGroupId'); entityCategory = 'Reference' }
            'Payment terms'   = [ordered]@{ targetEntity = 'PaymentTermEntity'; companySpecific = $true; keyFields = @('dataAreaId', 'Name') }
        }
    })
    Write-TestJson (Join-Path $resources 'entity-catalog.json') ([ordered]@{
        schemaVersion = 1
        entities = [ordered]@{
            'UnitOfMeasureEntity' = [ordered]@{ label = 'Units'; isPublic = $true; dmEnabled = $true; companySpecific = $false; keyFields = @('UnitSymbol') }
        }
    })
    foreach ($t in @(
        @{ Name = '010 - Test Setup';   Lines = @(@{ entity = 'Currencies'; entityCategory = 'Reference' }, @{ entity = 'Customer groups'; entityCategory = 'Master' }, @{ entity = 'Units'; entityCategory = 'Reference' }, @{ entity = 'Print management settings'; entityCategory = 'Parameters' }) },
        @{ Name = '010 - Test Setup (OData)'; Lines = @() },
        @{ Name = '020 - Test Finance'; Lines = @(@{ entity = 'Currencies'; entityCategory = 'Reference' }, @{ entity = 'Payment terms'; entityCategory = 'Master' }) }
    )) {
        $dir = Join-Path $resources $t.Name
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
        Write-TestJson (Join-Path $dir 'template.json') ([ordered]@{ schemaVersion = 1; templateId = $t.Name; origin = 'custom'; lines = @($t.Lines) })
    }

    # -- the same company exported from two environments --
    $hdrCur  = @('CURRENCYCODE', 'NAME', 'ROUNDINGPRECISION', 'SYMBOL')
    $hdrGrp  = @('CUSTOMERGROUPID', 'DESCRIPTION', 'PAYMENTTERMID')
    $hdrUnit = @('UNITSYMBOL', 'DESCRIPTION')
    $hdrPay  = @('PAYMTERMID', 'DESCRIPTION', 'NUMOFDAYS')
    $hdrPrn  = @('DOCUMENT', 'DESTINATION')
    $hdrSite = @('SITEID', 'NAME')

    $curA = @(, $hdrCur) + @(, @('EUR', 'Euro', '.010000', $null)) + @(, @('OLD', 'Retired', '1', 'O')) + @(, @('USD', 'US Dollar', '.010000', '$'))
    $curB = @(, $hdrCur) + @(, @('USD', 'US Dollars', '0.01', '$')) + @(, @('EUR', 'Euro', '0.01', '')) + @(, @('NEW', 'Newland', '0.01', 'N'))
    $grp  = @(, $hdrGrp) + @(, @('10', 'Wholesale', 'Net30')) + @(, @('20', 'Retail', 'Net10'))
    $unit = @(, $hdrUnit) + @(, @('ea', 'Each')) + @(, @('kg', 'Kilogram'))
    $pay  = @(, $hdrPay) + @(, @('Net10', '10 days', '10')) + @(, @('Net30', '30 days', '30'))
    $prn  = @(, $hdrPrn) + @(, @('Invoice', 'Screen'))
    $site = @(, $hdrSite) + @(, @('S1', 'Main site'))

    $pkgA = Join-Path $TestDrive 'packages\contoso-prod'
    $pkgB = Join-Path $TestDrive 'packages\contoso-uat'
    [void](New-TestPackage -Root $pkgA -Name '010-Test-Setup-USMF_20261201100000' -DefinitionGroupName '010 - Test Setup USMF' -Utf16 -Entities @(
        @{ Name = 'Currencies'; Rows = $curA; TargetEntity = 'CurrencyEntity' },
        @{ Name = 'Customer groups'; Rows = $grp },
        @{ Name = 'Units'; Rows = $unit; TargetEntity = 'UnitOfMeasureEntity' },
        @{ Name = 'Print management settings'; Rows = $prn },
        @{ Name = 'Sites'; Rows = $site }
    ))
    [void](New-TestPackage -Root $pkgA -Name '020-Test-Finance-USMF_20261201100500' -DefinitionGroupName '020 - Test Finance USMF' -Entities @(
        @{ Name = 'Currencies'; Rows = $curA },
        @{ Name = 'Payment terms'; Rows = $pay }
    ))
    # another company's export in the same download folder
    [void](New-TestPackage -Root $pkgA -Name '010-Test-Setup-DAT_20261201110000' -DefinitionGroupName '010 - Test Setup DAT' -Entities @(
        @{ Name = 'Currencies'; Rows = @(, $hdrCur) + @(, @('ZZZ', 'Other company', '1', 'Z')) }
    ))

    [void](New-TestPackage -Root $pkgB -Name '010-Test-Setup-USMF_20261202090000' -DefinitionGroupName '010 - Test Setup USMF' -Entities @(
        @{ Name = 'Currencies'; Rows = $curB },
        @{ Name = 'Customer groups'; Rows = $grp },
        @{ Name = 'Units'; Rows = $unit; TargetEntity = 'UnitOfMeasureEntity' },
        @{ Name = 'Print management settings'; NoFile = $true }
    ))
    [void](New-TestPackage -Root $pkgB -Name '020-Test-Finance-USMF_20261202090500' -DefinitionGroupName '020 - Test Finance USMF' -Entities @(
        @{ Name = 'Currencies'; Rows = $curB },
        @{ Name = 'Payment terms'; Rows = $pay }
    ))
    # an older export of the same template: superseded by the one above
    [void](New-TestPackage -Root $pkgB -Name '010-Test-Setup-USMF_20261125080000' -DefinitionGroupName '010 - Test Setup USMF' -Entities @(
        @{ Name = 'Currencies'; Rows = @(, $hdrCur) + @(, @('STALE', 'Stale', '1', 'S')) }
    ))

    $snapA = Join-Path $TestDrive 'snap\contoso-prod\USMF'
    $snapB = Join-Path $TestDrive 'snap\contoso-uat\USMF'
    $runA = Invoke-DmfPackageConversion -PackagePath $pkgA -OutPath $snapA -ResourcesPath $resources -LegalEntityId 'usmf'
    $runB = Invoke-DmfPackageConversion -PackagePath $pkgB -OutPath $snapB -ResourcesPath $resources -LegalEntityId 'USMF'
}

Describe 'Package names' {
    It 'applies the export package-name rule' {
        ConvertTo-DmfPackageSafeName -Name '010 - System Setup USMF' | Should -Be '010-System-Setup-USMF'
        ConvertTo-DmfPackageSafeName -Name '010 - Test Setup (OData) DAT' | Should -Be '010-Test-Setup-OData-DAT'
    }
    It 'splits a package folder name into template, company and export time' {
        $p = Split-DmfPackageFolderName -Name '010-Test-Setup-USMF_20261201100000'
        $p.SafeTemplate | Should -Be '010-Test-Setup'
        $p.LegalEntity  | Should -Be 'USMF'
        $p.Timestamp    | Should -Be ([DateTime]::new(2026, 12, 1, 10, 0, 0))
        Split-DmfPackageFolderName -Name 'my hand-made package' | Should -BeNullOrEmpty
    }
    It 'finds the template from the DefinitionGroupName without the company suffix' {
        $t = Resolve-DmfPackageTemplate -DefinitionGroupName '010 - Test Setup USMF' -FolderName 'x' -LegalEntityId 'USMF' -ResourcesPath $resources
        $t.Name   | Should -Be '010 - Test Setup'
        $t.Folder | Should -Be (Join-Path $resources '010 - Test Setup')
    }
    It 'finds the template from the folder name when the manifest does not name it' {
        (Resolve-DmfPackageTemplate -DefinitionGroupName '' -FolderName '020-Test-Finance-USMF_20261201100500' -LegalEntityId 'USMF' -ResourcesPath $resources).Name | Should -Be '020 - Test Finance'
        (Resolve-DmfPackageTemplate -DefinitionGroupName '' -FolderName '010-Test-Setup-OData-USMF_20261201100500' -LegalEntityId 'USMF' -ResourcesPath $resources).Name | Should -Be '010 - Test Setup (OData)'
    }
    It 'finds a template whose project name had illegal characters replaced and was shortened' {
        $res  = Join-Path $TestDrive 'resources-projectname'
        $long = 'Leave and absence (Multiple leave types per plan - Off) (OData)'
        foreach ($n in $long, 'Leave and absence (Multiple leave types per plan - Off)') { New-Item -ItemType Directory -Path (Join-Path $res $n) -Force | Out-Null }
        foreach ($n in $long, 'Leave and absence (Multiple leave types per plan - Off)') {
            $dgn = Get-DmfProjectName -TemplateId $n -LegalEntityId 'USMF'
            (Resolve-DmfPackageTemplate -DefinitionGroupName $dgn -FolderName 'x' -LegalEntityId 'USMF' -ResourcesPath $res).Name | Should -Be $n
        }
    }
    It 'falls back to the manifest name when no template folder matches' {
        $t = Resolve-DmfPackageTemplate -DefinitionGroupName 'Hand-made DAT' -FolderName 'Hand-made-DAT_20261201100500' -LegalEntityId 'DAT' -ResourcesPath $resources
        $t.Name   | Should -Be 'Hand-made'
        $t.Folder | Should -BeNullOrEmpty
    }
}

Describe 'Resolve-DmfPackageKeyFields' {
    It 'matches key fields to the columns without regard to case and uses the column spelling' {
        $k = Resolve-DmfPackageKeyFields -KnownKeys @('CurrencyCode') -Columns @('CURRENCYCODE', 'NAME')
        $k.KeyFields -join ',' | Should -Be 'CURRENCYCODE'
        $k.Keyless | Should -BeFalse
    }
    It 'drops a dataAreaId key without a column for a company-specific entity' {
        $k = Resolve-DmfPackageKeyFields -KnownKeys @('dataAreaId', 'CustomerGroupId') -Columns @('CUSTOMERGROUPID', 'DESCRIPTION') -CompanySpecific $true
        $k.KeyFields -join ',' | Should -Be 'CUSTOMERGROUPID'
        $k.Keyless | Should -BeFalse
        $k.Note    | Should -BeLike '*dataAreaId*'
    }
    It 'keeps dataAreaId when the sheet has the column' {
        $k = Resolve-DmfPackageKeyFields -KnownKeys @('dataAreaId', 'CustomerGroupId') -Columns @('DATAAREAID', 'CUSTOMERGROUPID') -CompanySpecific $true
        $k.KeyFields -join ',' | Should -Be 'DATAAREAID,CUSTOMERGROUPID'
    }
    It 'goes keyless when a key column is missing' {
        $k = Resolve-DmfPackageKeyFields -KnownKeys @('dataAreaId', 'Name') -Columns @('PAYMTERMID') -CompanySpecific $true
        @($k.KeyFields).Count | Should -Be 0
        $k.Keyless | Should -BeTrue
        $k.Note    | Should -BeLike '*not in the sheet: Name*'
    }
    It 'goes keyless when no key is known' {
        $k = Resolve-DmfPackageKeyFields -KnownKeys @() -Columns @('A')
        $k.Keyless      | Should -BeTrue
        $k.SingleRecord | Should -BeFalse
    }
    It 'treats an entity whose only key is a missing dataAreaId as one record per company' {
        $k = Resolve-DmfPackageKeyFields -KnownKeys @('dataAreaId') -Columns @('A') -CompanySpecific $true
        @($k.KeyFields).Count | Should -Be 0
        $k.Keyless      | Should -BeFalse
        $k.SingleRecord | Should -BeTrue
    }
}

Describe 'Get-DmfTemplateCategoryMap' {
    It 'reads entityCategory by label, case-insensitively' {
        $m = Get-DmfTemplateCategoryMap -Folder (Join-Path $resources '010 - Test Setup')
        $m['customer GROUPS'] | Should -Be 'Master'
        $m.ContainsKey('Sites') | Should -BeFalse
    }
    It 'returns an empty map for a folder without template.json or no folder' {
        (Get-DmfTemplateCategoryMap -Folder $TestDrive).Count | Should -Be 0
        (Get-DmfTemplateCategoryMap -Folder '').Count | Should -Be 0
    }
}

Describe 'Invoke-DmfPackageConversion: packages and companies' {
    It 'keeps one company and reports the others' {
        $runA.LegalEntity | Should -Be 'USMF'
        ($runA.Packages | Where-Object Name -eq '010-Test-Setup-DAT_20261201110000').Status | Should -Be 'OtherCompany'
    }
    It 'uses the newest export of a template and reports the older one as superseded' {
        ($runB.Packages | Where-Object Name -eq '010-Test-Setup-USMF_20261125080000').Status | Should -Be 'Superseded'
        $cur = Read-DmfEntitySnapshot -Path (Join-Path $snapB 'Currencies.json')
        @($cur.Records | Where-Object { $_.CURRENCYCODE -eq 'STALE' }).Count | Should -Be 0
    }
    It 'refuses to guess the company when packages of several companies are present' {
        { Invoke-DmfPackageConversion -PackagePath $pkgA -OutPath (Join-Path $TestDrive 'never') -ResourcesPath $resources -WhatIf } | Should -Throw '*several companies*'
    }
    It 'names the environment after the package folder by default' {
        $runA.EnvironmentName | Should -Be 'contoso-prod'
    }
    It 'reads a UTF-16 manifest' {
        $bytes = [System.IO.File]::ReadAllBytes((Join-Path $pkgA '010-Test-Setup-USMF_20261201100000\Manifest.xml'))
        $bytes[0] | Should -Be 0xFF
        $bytes[1] | Should -Be 0xFE
        @($runA.Entities | Where-Object Package -eq '010-Test-Setup-USMF_20261201100000').Count | Should -BeGreaterThan 0
    }
}

Describe 'Invoke-DmfPackageConversion: the entity snapshot' {
    BeforeAll {
        $cur  = Read-TestJson (Join-Path $snapA 'Currencies.json')
        $grpS = Read-TestJson (Join-Path $snapA 'Customer groups.json')
    }
    It 'writes the pull envelope plus source and entityCategory' {
        $names = @($cur.PSObject.Properties | ForEach-Object Name)
        foreach ($n in 'schemaVersion', 'entity', 'targetEntity', 'collection', 'environment', 'environmentUrl', 'legalEntity', 'companySpecific',
                       'keyFields', 'pulledAt', 'elapsedSeconds', 'recordCount', 'truncated', 'fields', 'records', 'source', 'entityCategory') {
            $names | Should -Contain $n
        }
        $cur.source         | Should -Be 'dmf-package'
        $cur.entityCategory | Should -Be 'Reference'
        $cur.entity         | Should -Be 'Currencies'
        $cur.targetEntity   | Should -Be 'CurrencyEntity'
        $cur.environment    | Should -Be 'contoso-prod'
        $cur.legalEntity    | Should -Be 'USMF'
        $cur.truncated      | Should -BeFalse
    }
    It 'reads back through Read-DmfEntitySnapshot' {
        $s = Read-DmfEntitySnapshot -Path (Join-Path $snapA 'Currencies.json')
        $s.RecordCount | Should -Be 3
        $s.KeyFields -join ',' | Should -Be 'CURRENCYCODE'
        $s.Fields -join ','    | Should -Be ($hdrCur -join ',')
        ($s.Records | ForEach-Object CURRENCYCODE) -join ',' | Should -Be 'EUR,OLD,USD'
    }
    It 'records the export time from the package name as pulledAt' {
        # 2026-12-01 10:05:00 local, the newer of the two packages that hold Currencies
        $expected = ([DateTime]::new(2026, 12, 1, 10, 5, 0)).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
        (Read-DmfEntitySnapshot -Path (Join-Path $snapA 'Currencies.json')).PulledAt | Should -Be $expected
    }
    It 'takes the template category before the entity map category' {
        $grpS.entityCategory  | Should -Be 'Master'
        $grpS.companySpecific | Should -BeTrue
        $grpS.keyFields -join ',' | Should -Be 'CUSTOMERGROUPID'
    }
    It 'falls back to the entity catalog for key fields' {
        (Read-TestJson (Join-Path $snapA 'Units.json')).keyFields -join ',' | Should -Be 'UNITSYMBOL'
    }
    It 'writes an empty keyFields when the key cannot be matched, and omits an unknown category' {
        $pay = Read-TestJson (Join-Path $snapA 'Payment terms.json')
        @($pay.keyFields).Count | Should -Be 0
        $site = Read-TestJson (Join-Path $snapA 'Sites.json')
        @($site.keyFields).Count | Should -Be 0
        $site.PSObject.Properties['entityCategory'] | Should -BeNullOrEmpty
    }
    It 'reports the keyless entities and why' {
        $k = @($runA.Entities | Where-Object Keyless | Sort-Object Entity)
        ($k | ForEach-Object Entity) -join ',' | Should -Be 'Payment terms,Print management settings,Sites'
        ($k | Where-Object Entity -eq 'Payment terms').KeyNote | Should -BeLike '*Name*'
        ($k | Where-Object Entity -eq 'Sites').KeyNote | Should -Be 'no key known for this entity'
    }
}

Describe 'Invoke-DmfPackageConversion: _pull.json' {
    BeforeAll {
        $idxA = Read-DmfPullIndex -Folder $snapA
        $idxB = Read-DmfPullIndex -Folder $snapB
    }
    It 'records each entity as Pulled with templates, count, file and category' {
        $e = $idxA.entities['Currencies']
        $e['status']         | Should -Be 'Pulled'
        $e['recordCount']    | Should -Be 3
        $e['file']           | Should -Be 'Currencies.json'
        $e['entityCategory'] | Should -Be 'Reference'
        $e['source']         | Should -Be 'dmf-package'
        (@($e['templates']) | Sort-Object) -join '|' | Should -Be '010 - Test Setup|020 - Test Finance'
    }
    It 'records a manifest entity without a data file as NoDataFile with a reason' {
        $e = $idxB.entities['Print management settings']
        $e['status'] | Should -Be 'NoDataFile'
        $e['reason'] | Should -BeLike "*'Print management settings.xlsx' is not in the package*"
        @($e['templates']) -join '|' | Should -Be '010 - Test Setup'
        Test-Path (Join-Path $snapB 'Print management settings.json') | Should -BeFalse
    }
    It 'writes the run header' {
        $idxA.environment | Should -Be 'contoso-prod'
        $idxA.legalEntity | Should -Be 'USMF'
        (@($idxA.lastRun.templates) -join '|') | Should -Be '010 - Test Setup|020 - Test Finance'
        $idxA.lastRun.source | Should -Be 'dmf-package'
    }
}

Describe 'End to end: two environments compared' {
    BeforeAll {
        $cmp = Compare-DmfSnapshotFolders -ReferencePath $snapA -DifferencePath $snapB
        $findings = @(ConvertTo-DmfCompareFindings -Comparison $cmp)
    }
    It 'finds exactly the planted differences' {
        $text = @($findings | ForEach-Object { '{0}|{1}|{2}|{3}|{4}|{5}' -f $_.Entity, $_.ChangeType, $_.Key, $_.Field, $_.ReferenceValue, $_.DifferenceValue } | Sort-Object)
        $text -join "`n" | Should -Be (@(
            'Currencies|Added|CURRENCYCODE=NEW|||'
            'Currencies|Changed|CURRENCYCODE=USD|NAME|US Dollar|US Dollars'
            'Currencies|Removed|CURRENCYCODE=OLD|||'
            'Print management settings|EntityOnlyInReference||||'
            'Sites|EntityOnlyInReference||||'
        ) -join "`n")
    }
    It 'treats D365 number text and gaps as equal values' {
        $c = $cmp.Entities | Where-Object Entity -eq 'Currencies'
        $c.Result.UnchangedCount | Should -Be 1     # EUR: '.010000' vs '0.01', missing vs empty symbol
    }
    It 'gives the one-sided entities the reason from the other side' {
        ($cmp.Entities | Where-Object Entity -eq 'Print management settings').Reason | Should -BeLike 'NoDataFile -- *'
        ($cmp.Entities | Where-Object Entity -eq 'Sites').Reason | Should -Be 'not in scope of that pull'
    }
    It 'compares the keyless entity without false differences' {
        $p = $cmp.Entities | Where-Object Entity -eq 'Payment terms'
        $p.Result.Keyless | Should -BeTrue
        ($p.Result.Added.Count + $p.Result.Removed.Count) | Should -Be 0
    }
    It 'rolls the results up per template' {
        $t1 = $cmp.Templates | Where-Object Template -eq '010 - Test Setup'
        $t1.EntityCount     | Should -Be 5
        $t1.Compared        | Should -Be 3
        $t1.Identical       | Should -Be 2
        $t1.WithChanges     | Should -Be 1
        $t1.OnlyInReference | Should -Be 2
        $t2 = $cmp.Templates | Where-Object Template -eq '020 - Test Finance'
        $t2.Entities -join ',' | Should -Be 'Currencies,Payment terms'
    }
    It 'filters by template' {
        $only = Compare-DmfSnapshotFolders -ReferencePath $snapA -DifferencePath $snapB -Template '020*'
        ($only.Entities | ForEach-Object Entity) -join ',' | Should -Be 'Currencies,Payment terms'
    }
}

Describe 'DMF against OData field names' {
    It 'matches upper-case DMF columns to OData property names once, without schema drift' {
        $odata = Join-Path $TestDrive 'snap\odata\USMF'
        New-Item -ItemType Directory -Path $odata -Force | Out-Null
        Write-TestJson (Join-Path $odata 'Currencies.json') ([ordered]@{
            schemaVersion = 1; entity = 'Currencies'; keyFields = @('CurrencyCode'); recordCount = 3
            fields = @('@odata.etag', 'CurrencyCode', 'Name', 'RoundingPrecision', 'Symbol')
            records = @(
                [ordered]@{ '@odata.etag' = 'W/"1"'; CurrencyCode = 'EUR'; Name = 'Euro';      RoundingPrecision = '0.01'; Symbol = '' }
                [ordered]@{ '@odata.etag' = 'W/"2"'; CurrencyCode = 'OLD'; Name = 'Retired';   RoundingPrecision = '1';  Symbol = 'O' }
                [ordered]@{ '@odata.etag' = 'W/"3"'; CurrencyCode = 'USD'; Name = 'US Dollar'; RoundingPrecision = '0.01'; Symbol = 'X' }
            )
        })
        $cmp = Compare-DmfSnapshotFolders -ReferencePath $snapA -DifferencePath $odata -Entity 'Currencies'
        $r = ($cmp.Entities | Where-Object Entity -eq 'Currencies').Result
        @($r.SchemaDrift.ReferenceOnly).Count  | Should -Be 0
        @($r.SchemaDrift.DifferenceOnly).Count | Should -Be 0
        @($r.Changed).Count | Should -Be 1
        @($r.Changed[0].Fields | ForEach-Object Field) -join ',' | Should -Be 'SYMBOL'
    }
}

Describe 'ConvertFrom-DmfPackage.ps1' {
    It 'writes nothing with -WhatIf' {
        $out = Join-Path $TestDrive 'whatif\USMF'
        $res = @(& $scriptPath -PackagePath $pkgB -OutPath $out -ResourcesPath $resources -LegalEntityId USMF -WhatIf -PassThru 6>$null)
        Test-Path -LiteralPath $out | Should -BeFalse
        $res.Count | Should -Be 5
        ($res | Where-Object Entity -eq 'Currencies').RecordCount | Should -Be 3
        ($res | Where-Object Entity -eq 'Currencies').File | Should -Be ''
    }
    It 'converts a single package folder and emits one object per entity' {
        $out = Join-Path $TestDrive 'single\USMF'
        $res = @(& $scriptPath -PackagePath (Join-Path $pkgB '020-Test-Finance-USMF_20261202090500') -OutPath $out -ResourcesPath $resources -PassThru 6>$null)
        ($res | ForEach-Object Entity) -join ',' | Should -Be 'Currencies,Payment terms'
        $first = $res[0]
        foreach ($n in 'Package', 'Template', 'Entity', 'Status', 'RecordCount', 'KeyFields', 'Keyless', 'File') { $first.PSObject.Properties.Name | Should -Contain $n }
        $first.Template | Should -Be '020 - Test Finance'
        $first.KeyFields -join ',' | Should -Be 'CURRENCYCODE'
        Test-Path -LiteralPath $first.File | Should -BeTrue
        (Read-DmfPullIndex -Folder $out).environment | Should -Be 'contoso-uat'
    }
}
