<#
.SYNOPSIS
    Turns expanded DMF export packages into snapshot folders in the format the
    OData pull writes (<Entity>.json plus _pull.json), so
    Compare-EnvironmentData.ps1 can compare them.

.DESCRIPTION
    Dot-source this file (after DmfOutput.ps1, DmfTemplate.ps1, DmfPull.ps1,
    DmfMetadata.ps1, DmfEntityCatalog.ps1 and DmfXlsx.ps1) to import:

        ConvertTo-DmfPackageSafeName     -- the name rule Invoke-ProjectExport.ps1 uses for packages
        Split-DmfPackageFolderName       -- '<template>-<LE>_<yyyyMMddHHmmss>' -> parts
        Get-DmfPackageFolders            -- package folders under a path (or the path itself)
        Resolve-DmfPackageTemplate       -- package -> template name and resources/ folder
        Get-DmfTemplateCategoryMap       -- label -> entityCategory from template.json
        Resolve-DmfPackageKeyFields      -- known key fields matched to the sheet's columns
        Write-DmfPackageEntitySnapshot   -- <Entity>.json, same envelope as Write-DmfEntitySnapshot
        Invoke-DmfPackageConversion      -- the whole conversion for one environment + company

    Package layout
    --------------
    Invoke-ProjectExport.ps1 -Mode Dmf names each data project '<template>
    <LE>', exports it as package '<safe template>-<LE>_<yyyyMMddHHmmss>'
    (every character other than A-Z, a-z, 0-9 becomes '-', runs of '-'
    collapse) and extracts it to a folder of that name.  The folder holds
    Manifest.xml (UTF-16 or UTF-8), PackageHeader.xml and one data file per
    entity, named by the manifest line's InputFilePath -- '<entity label>.xlsx'
    with characters that are invalid in file names removed.

    Snapshot contract
    -----------------
    Each <Entity>.json carries the envelope Write-DmfEntitySnapshot writes
    (schemaVersion, entity, targetEntity, collection, environment,
    environmentUrl, legalEntity, companySpecific, keyFields, pulledAt,
    elapsedSeconds, recordCount, truncated, fields, records) plus two
    optional properties: source = 'dmf-package', and entityCategory when the
    template's template.json (or entity-map.json) knows it.  collection and
    environmentUrl are null: no OData collection or URL is involved.
    pulledAt is the export time taken from the package folder name.

    Column names stay as the sheet has them (DMF staging names, usually upper
    case); values stay strings.  keyFields are the known key fields (entity
    map, then the entity catalog) written with the sheet's spelling.  For a
    company-specific entity a dataAreaId key that has no column is dropped,
    because the folder holds one company.  If no key is known, or another key
    column is missing, keyFields is empty and the comparison runs keyless.

    _pull.json gets one entry per manifest line through Set-DmfPullIndexEntry:
    status Pulled (or NoDataFile / Unsupported / Failed with a reason), the
    templates, recordCount, file, plus entityCategory, source and package.
#>


function ConvertTo-DmfPackageSafeName {
    <#
    .SYNOPSIS  The package-name rule of Invoke-ProjectExport.ps1: non-alphanumerics -> '-', runs collapsed.
    #>
    param([Parameter(Mandatory)][AllowEmptyString()][string]$Name)
    return (($Name -replace '[^A-Za-z0-9]', '-') -replace '-{2,}', '-')
}


function Split-DmfPackageFolderName {
    <#
    .SYNOPSIS
        Splits '<safe template>-<LE>_<yyyyMMddHHmmss>' into its parts.
    .OUTPUTS
        [pscustomobject] SafeTemplate, LegalEntity, Timestamp ([DateTime], local), or $null
    #>
    param([Parameter(Mandatory)][string]$Name)
    $m = [regex]::Match($Name, '^(?<t>.+)-(?<le>[A-Za-z0-9]+)_(?<ts>\d{14})$')
    if (-not $m.Success) { return $null }
    $ts = [DateTime]::MinValue
    $ok = [DateTime]::TryParseExact($m.Groups['ts'].Value, 'yyyyMMddHHmmss', [System.Globalization.CultureInfo]::InvariantCulture,
        [System.Globalization.DateTimeStyles]::AssumeLocal, [ref]$ts)
    return [pscustomobject]@{
        SafeTemplate = $m.Groups['t'].Value
        LegalEntity  = $m.Groups['le'].Value.ToUpperInvariant()
        Timestamp    = $(if ($ok) { $ts } else { $null })
    }
}


function Get-DmfPackageFolders {
    <#
    .SYNOPSIS
        Package folders (folders holding a Manifest.xml): the path itself when it
        is one, otherwise its immediate sub-folders.  Sorted by name.
    #>
    param([Parameter(Mandatory)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Container)) { throw "Package path not found: '$Path'" }
    if (Test-Path -LiteralPath (Join-Path $Path 'Manifest.xml') -PathType Leaf) { return @(Get-Item -LiteralPath $Path) }
    return @(Get-ChildItem -LiteralPath $Path -Directory |
        Where-Object { Test-Path -LiteralPath (Join-Path $_.FullName 'Manifest.xml') -PathType Leaf } |
        Sort-Object -Property Name)
}


function Resolve-DmfPackageTemplate {
    <#
    .SYNOPSIS
        Works out which template a package was exported from.

    .DESCRIPTION
        Candidates, in order: the manifest's DefinitionGroupName without a
        trailing ' <LE>' (the export project is named '<template> <LE>'), then
        the folder name's template part.  The first candidate that names a
        folder under -ResourcesPath (directly, or by the package-name rule)
        wins.  Failing that, a folder whose export project name
        (Get-DmfProjectName, from DmfProject.ps1 when it is loaded) equals the
        DefinitionGroupName wins: that name has D365's illegal characters
        replaced and can be shortened to 60 characters, so it need not spell
        the folder.  Otherwise the first candidate is used without a folder.

    .OUTPUTS
        [pscustomobject]  Name, Folder (resources/<template> path or $null)
    #>
    param(
        [AllowEmptyString()][string]$DefinitionGroupName,
        [Parameter(Mandatory)][string]$FolderName,
        [AllowEmptyString()][string]$LegalEntityId,
        [AllowEmptyString()][string]$ResourcesPath
    )

    $candidates = [System.Collections.Generic.List[string]]::new()
    if (-not [string]::IsNullOrWhiteSpace($DefinitionGroupName)) {
        $dgn = $DefinitionGroupName.Trim()
        if ($LegalEntityId -and $dgn.EndsWith(" $LegalEntityId", [System.StringComparison]::OrdinalIgnoreCase)) {
            $dgn = $dgn.Substring(0, $dgn.Length - $LegalEntityId.Length - 1).TrimEnd()
        }
        if ($dgn) { $candidates.Add($dgn) }
    }
    $parts = Split-DmfPackageFolderName -Name $FolderName
    $candidates.Add($(if ($null -ne $parts) { $parts.SafeTemplate } else { $FolderName }))

    if ($ResourcesPath -and (Test-Path -LiteralPath $ResourcesPath -PathType Container)) {
        $dirs = @(Get-ChildItem -LiteralPath $ResourcesPath -Directory)
        foreach ($c in $candidates) {
            $direct = @($dirs | Where-Object { $_.Name -ieq $c })
            if ($direct.Count -gt 0) { return [pscustomobject]@{ Name = $direct[0].Name; Folder = $direct[0].FullName } }
            $safe = (ConvertTo-DmfPackageSafeName -Name $c).Trim('-')
            $bySafe = @($dirs | Where-Object { (ConvertTo-DmfPackageSafeName -Name $_.Name).Trim('-') -ieq $safe })
            if ($bySafe.Count -gt 0) { return [pscustomobject]@{ Name = $bySafe[0].Name; Folder = $bySafe[0].FullName } }
        }
        if (-not [string]::IsNullOrWhiteSpace($DefinitionGroupName) -and (Get-Command Get-DmfProjectName -ErrorAction SilentlyContinue)) {
            $byProject = @($dirs | Where-Object {
                (Get-DmfProjectName -TemplateId $_.Name -LegalEntityId $LegalEntityId) -ieq $DefinitionGroupName.Trim()
            })
            if ($byProject.Count -gt 0) { return [pscustomobject]@{ Name = $byProject[0].Name; Folder = $byProject[0].FullName } }
        }
    }
    return [pscustomobject]@{ Name = $candidates[0]; Folder = $null }
}


function Get-DmfTemplateCategoryMap {
    <#
    .SYNOPSIS  Entity label -> entityCategory from a template folder's template.json (case-insensitive).
    #>
    param([AllowEmptyString()][string]$Folder)
    $map = [hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    if (-not $Folder) { return $map }
    $sidecar = Read-TemplateSidecar -Folder $Folder
    if ($null -eq $sidecar) { return $map }
    $lines = $sidecar.PSObject.Properties['lines']
    if ($null -eq $lines -or $null -eq $lines.Value) { return $map }
    foreach ($l in @($lines.Value)) {
        $e = $l.PSObject.Properties['entity']; $c = $l.PSObject.Properties['entityCategory']
        if ($null -ne $e -and $null -ne $c -and $e.Value -and $c.Value) { $map[[string]$e.Value] = [string]$c.Value }
    }
    return $map
}


function Resolve-DmfPackageKeyFields {
    <#
    .SYNOPSIS
        Matches known key fields to a sheet's columns, case-insensitively.

    .PARAMETER KnownKeys
        Key fields from the entity map or catalog (OData spelling).

    .OUTPUTS
        [pscustomobject]  KeyFields (sheet spelling; empty = keyless), Keyless,
        SingleRecord, Note (why keyless, or which key was dropped)

        SingleRecord: a company-specific entity whose only key is dataAreaId
        (a parameters record: one row per company).  The sheet has no
        dataAreaId column and the folder holds one company, so the row needs
        no key: KeyFields is empty, Keyless is $false, and the comparison
        pairs the one row on each side.
    #>
    param(
        [AllowEmptyCollection()][string[]]$KnownKeys = @(),
        [Parameter(Mandatory)][AllowEmptyCollection()][string[]]$Columns,
        [bool]$CompanySpecific = $false
    )
    $known = @($KnownKeys | Where-Object { $_ })
    if ($known.Count -eq 0) {
        return [pscustomobject]@{ KeyFields = @(); Keyless = $true; SingleRecord = $false; Note = 'no key known for this entity' }
    }
    $byName = [hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($c in $Columns) { if (-not $byName.ContainsKey($c)) { $byName[$c] = $c } }

    $keys = [System.Collections.Generic.List[string]]::new()
    $missing = [System.Collections.Generic.List[string]]::new()
    $note = ''
    foreach ($k in $known) {
        if ($byName.ContainsKey($k)) { $keys.Add([string]$byName[$k]); continue }
        if ($CompanySpecific -and $k -ieq 'dataAreaId') { $note = 'dataAreaId has no column (one company per folder); key without it'; continue }
        $missing.Add($k)
    }
    if ($missing.Count -gt 0) {
        return [pscustomobject]@{ KeyFields = @(); Keyless = $true; SingleRecord = $false; Note = "key column(s) not in the sheet: $($missing -join ', ')" }
    }
    if ($keys.Count -eq 0) {
        # Only reachable through the dataAreaId branch above: one record per company.
        return [pscustomobject]@{ KeyFields = @(); Keyless = $false; SingleRecord = $true; Note = 'one record per company (the only key is dataAreaId); compared as a single record' }
    }
    return [pscustomobject]@{ KeyFields = $keys.ToArray(); Keyless = $false; SingleRecord = $false; Note = $note }
}


function Write-DmfPackageEntitySnapshot {
    <#
    .SYNOPSIS
        Writes <Entity>.json for one entity read from a package: the
        Write-DmfEntitySnapshot envelope plus source and entityCategory.
    .OUTPUTS
        [string]  the file path written.
    #>
    param(
        [Parameter(Mandatory)][string]$Folder,
        [Parameter(Mandatory)][string]$EntityName,
        [AllowEmptyString()][string]$TargetEntity,
        [AllowEmptyString()][string]$EnvironmentName,
        [Parameter(Mandatory)][string]$LegalEntityId,
        [bool]$CompanySpecific = $false,
        [AllowEmptyCollection()][string[]]$KeyFields = @(),
        [bool]$SingleRecord = $false,
        [Parameter(Mandatory)][AllowEmptyCollection()][string[]]$Columns,
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Records,
        [AllowEmptyString()][string]$EntityCategory,
        [Nullable[DateTime]]$PulledAt,
        [double]$ElapsedSeconds = 0
    )

    $keys = @($KeyFields)
    # Same ordering as Write-DmfEntitySnapshot; @() keeps 0/1 results arrays on PS 5.1.
    $sorted = @(if ($keys.Count -gt 0) {
        $Records | Sort-Object -Property @{ Expression = { Get-DmfRecordKeyString -Record $_ -KeyFields $keys } }
    } else { $Records })

    $when = if ($null -ne $PulledAt) { [DateTime]$PulledAt } else { Get-Date }
    $envelope = [ordered]@{
        schemaVersion   = 1
        entity          = $EntityName
        targetEntity    = $(if ($TargetEntity) { $TargetEntity } else { $null })
        collection      = $null
        environment     = $(if ($EnvironmentName) { $EnvironmentName } else { $null })
        environmentUrl  = $null
        legalEntity     = $LegalEntityId.ToUpperInvariant()
        companySpecific = $CompanySpecific
        keyFields       = $keys
        pulledAt        = $when.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
        elapsedSeconds  = [Math]::Round($ElapsedSeconds, 1)
        recordCount     = $sorted.Count
        truncated       = $false
        source          = 'dmf-package'
    }
    if ($SingleRecord)   { $envelope.singleRecord = $true }
    if ($EntityCategory) { $envelope.entityCategory = $EntityCategory }
    # The header row, not the union of record properties: an empty sheet still
    # reports its columns, so a comparison can show schema drift.
    $envelope.fields  = @($Columns)
    $envelope.records = $sorted

    $path = Join-Path $Folder (Get-DmfSnapshotFileName -EntityName $EntityName)
    Write-DmfJsonAtomic -Path $path -Json ($envelope | ConvertTo-Json -Depth 10)
    return $path
}


function Get-DmfPackageLookup {
    # Entity map and (lazily) the entity catalog for key fields / company flag / category.
    param([AllowEmptyString()][string]$ResourcesPath, $EntityMap, [AllowEmptyString()][string]$CatalogPath)
    if ($null -eq $EntityMap) {
        $mapPath = if ($ResourcesPath) { Join-Path $ResourcesPath 'entity-map.json' } else { '' }
        $EntityMap = if ($mapPath -and (Test-Path -LiteralPath $mapPath -PathType Leaf)) { Get-DmfEntityMap -Path $mapPath } else { $null }
    }
    if (-not $PSBoundParameters.ContainsKey('CatalogPath')) {
        $CatalogPath = if ($ResourcesPath) { Join-Path $ResourcesPath 'entity-catalog.json' } else { '' }
    }
    return [pscustomobject]@{ Map = $EntityMap; CatalogPath = $CatalogPath; Catalog = $null; CatalogLoaded = $false }
}


function Find-DmfPackageEntityInfo {
    # Key fields, company flag and category for one label: entity map first, then the catalog.
    # A map entry for another entity than the manifest's TargetEntity is not used: one
    # label can name several entities (Worker: HcmWorkerEntity, PayrollWorkerBenefitPlanEntity).
    param([Parameter(Mandatory)]$Lookup, [Parameter(Mandatory)][string]$EntityName, [AllowEmptyString()][string]$TargetEntity)

    $info = [pscustomobject]@{ KeyFields = @(); CompanySpecific = $false; Category = ''; Target = $TargetEntity; KeySource = '' }
    $entry = $null
    if ($null -ne $Lookup.Map) { $entry = Get-DmfEntityMapEntry -Map $Lookup.Map -EntityName $EntityName }
    if ($null -ne $entry -and $TargetEntity -and $entry.targetEntity -and ([string]$entry.targetEntity -ine $TargetEntity)) { $entry = $null }
    if ($null -ne $entry) {
        if ($entry.companySpecific -eq $true) { $info.CompanySpecific = $true }
        if ($entry.entityCategory) { $info.Category = [string]$entry.entityCategory }
        if (-not $info.Target -and $entry.targetEntity) { $info.Target = [string]$entry.targetEntity }
        if (@($entry.keyFields).Count -gt 0) { $info.KeyFields = @($entry.keyFields); $info.KeySource = 'entity-map.json' }
    }
    if ($info.KeySource) { return $info }

    if (-not $Lookup.CatalogLoaded) {
        $Lookup.CatalogLoaded = $true
        if ($Lookup.CatalogPath -and (Test-Path -LiteralPath $Lookup.CatalogPath -PathType Leaf)) {
            $doc = Get-DmfEntityCatalog -Path $Lookup.CatalogPath
            if ($null -ne $doc) {
                $entities = @(ConvertTo-DmfCatalogEntities -Document $doc)
                $byName = [hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
                foreach ($e in $entities) { $byName[$e.Name] = $e }
                $Lookup.Catalog = [pscustomobject]@{ ByName = $byName; Labels = (New-DmfCatalogLabelLookup -Entities $entities) }
            }
        }
    }
    if ($null -eq $Lookup.Catalog) { return $info }
    $cat = $null
    if ($info.Target -and $Lookup.Catalog.ByName.ContainsKey($info.Target)) { $cat = $Lookup.Catalog.ByName[$info.Target] }
    if ($null -eq $cat) { $cat = Find-DmfCatalogEntity -Label $EntityName -Index $Lookup.Catalog.Labels }
    if ($null -ne $cat) {
        if ($null -eq $entry -or $null -eq $entry.companySpecific) { $info.CompanySpecific = [bool]$cat.CompanySpecific }
        if (-not $info.Target) { $info.Target = $cat.Name }
        if (@($cat.KeyFields).Count -gt 0) { $info.KeyFields = @($cat.KeyFields); $info.KeySource = 'entity-catalog.json' }
    }
    return $info
}


function Invoke-DmfPackageConversion {
    <#
    .SYNOPSIS
        Converts every expanded package for one environment + company into a
        snapshot folder.

    .DESCRIPTION
        1. Finds the package folders and reads each Manifest.xml.
        2. Keeps the packages of one company: -LegalEntityId, or the single
           company the folder names show (more than one is an error).
        3. Resolves each package's template; when one template was exported
           more than once, the newest package wins and the others are
           reported as Superseded.
        4. For each entity label: the templates that list it, and the newest
           package that has its data file.  Reads the sheet, matches the key,
           writes <Entity>.json and the _pull.json entry.  An entity whose
           data file is missing in every package is recorded as NoDataFile.

    .PARAMETER OnEntity
        Called with each entity result as it is produced (console output).

    .OUTPUTS
        [pscustomobject]  OutPath, EnvironmentName, LegalEntity, Packages[]
        (Name, Folder, Template, LegalEntity, ExportedAt, EntityCount, Status,
        Reason), Entities[] (Package, Template, Templates, Entity,
        TargetEntity, Status, Reason, RecordCount, KeyFields, Keyless,
        KeyNote, EntityCategory, File, Warnings), WhatIf
    #>
    param(
        [Parameter(Mandatory)][string]$PackagePath,
        [Parameter(Mandatory)][string]$OutPath,
        [AllowEmptyString()][string]$ResourcesPath,
        [AllowEmptyString()][string]$LegalEntityId,
        [AllowEmptyString()][string]$EnvironmentName,
        $EntityMap,
        [AllowEmptyString()][string]$CatalogPath,
        [string]$Tool = 'ConvertFrom-DmfPackage.ps1',
        [scriptblock]$OnEntity,
        [switch]$WhatIf
    )

    $startedAt = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    $folders = @(Get-DmfPackageFolders -Path $PackagePath)
    if ($folders.Count -eq 0) { throw "No package folders (with a Manifest.xml) under '$PackagePath'." }

    if (-not $EnvironmentName) {
        $isPackage = Test-Path -LiteralPath (Join-Path $PackagePath 'Manifest.xml') -PathType Leaf
        $base = if ($isPackage) { Split-Path (Split-Path $PackagePath -Parent) -Leaf } else { Split-Path $PackagePath -Leaf }
        $EnvironmentName = $base
    }

    # -- 1. Read the manifests -----------------------------------------------
    $packages = [System.Collections.Generic.List[pscustomobject]]::new()
    foreach ($f in $folders) {
        $parts = Split-DmfPackageFolderName -Name $f.Name
        $pkg = [pscustomobject]@{
            Name        = $f.Name
            Folder      = $f.FullName
            Template    = ''
            TemplateFolder = $null
            LegalEntity = $(if ($null -ne $parts) { $parts.LegalEntity } else { '' })
            ExportedAt  = $(if ($null -ne $parts -and $null -ne $parts.Timestamp) { $parts.Timestamp } else { (Get-Item -LiteralPath (Join-Path $f.FullName 'Manifest.xml')).LastWriteTime })
            EntityCount = 0
            Status      = 'Used'
            Reason      = ''
            Manifest    = $null
        }
        try {
            $pkg.Manifest = Read-DmfManifest -Path (Join-Path $f.FullName 'Manifest.xml')
            $pkg.EntityCount = @($pkg.Manifest.Lines).Count
        } catch {
            $pkg.Status = 'Failed'; $pkg.Reason = "Manifest.xml could not be read: $($_.Exception.Message)"
        }
        $packages.Add($pkg)
    }

    # -- 2. One company ------------------------------------------------------
    if ($LegalEntityId) {
        $le = $LegalEntityId.ToUpperInvariant()
        foreach ($p in $packages) {
            if ($p.LegalEntity -and $p.LegalEntity -ne $le -and $p.Status -eq 'Used') { $p.Status = 'OtherCompany'; $p.Reason = "exported for $($p.LegalEntity)" }
        }
    } else {
        $les = @($packages | Where-Object { $_.LegalEntity } | ForEach-Object { $_.LegalEntity } | Sort-Object -Unique)
        if ($les.Count -gt 1) { throw "Packages under '$PackagePath' belong to several companies ($($les -join ', ')).  Pass -LegalEntityId to choose one." }
        if ($les.Count -eq 0) { throw "The company cannot be read from the package folder names (expected '<template>-<LE>_<yyyyMMddHHmmss>').  Pass -LegalEntityId." }
        $le = $les[0]
    }

    # -- 3. Templates; newest export of each template wins -------------------
    foreach ($p in $packages) {
        $dgn = if ($null -ne $p.Manifest) { $p.Manifest.DefinitionGroupName } else { '' }
        $t = Resolve-DmfPackageTemplate -DefinitionGroupName $dgn -FolderName $p.Name -LegalEntityId $le -ResourcesPath $ResourcesPath
        $p.Template = $t.Name; $p.TemplateFolder = $t.Folder
    }
    $used = @($packages | Where-Object { $_.Status -eq 'Used' })
    foreach ($grp in ($used | Group-Object -Property { $_.Template.ToUpperInvariant() })) {
        $ordered = @($grp.Group | Sort-Object -Property ExportedAt -Descending)
        for ($i = 1; $i -lt $ordered.Count; $i++) { $ordered[$i].Status = 'Superseded'; $ordered[$i].Reason = "newer export of '$($ordered[0].Template)': $($ordered[0].Name)" }
    }
    $used = @($packages | Where-Object { $_.Status -eq 'Used' } | Sort-Object -Property ExportedAt -Descending)
    if ($used.Count -eq 0) { throw "No usable package for company $le under '$PackagePath'." }

    # -- 4. Entity plan: label -> templates, newest package with data --------
    $plan  = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $order = [System.Collections.Generic.List[string]]::new()
    foreach ($p in @($used | Sort-Object -Property Name)) {
        foreach ($line in $p.Manifest.Lines) {
            if (-not $plan.ContainsKey($line.EntityName)) {
                $plan[$line.EntityName] = [pscustomobject]@{ Entity = $line.EntityName; Templates = [System.Collections.Generic.List[string]]::new(); Sources = [System.Collections.Generic.List[object]]::new() }
                $order.Add($line.EntityName)
            }
            $item = $plan[$line.EntityName]
            if (-not ($item.Templates -contains $p.Template)) { $item.Templates.Add($p.Template) }
            $leaf = Split-Path -Leaf ([string]$line.InputFilePath)
            $candidates = @($leaf, ((ConvertTo-DmfSafeFileName -Name $line.EntityName) + '.xlsx')) | Where-Object { $_ } | Select-Object -Unique
            $dataFile = $null
            foreach ($c in $candidates) { $full = Join-Path $p.Folder $c; if (Test-Path -LiteralPath $full -PathType Leaf) { $dataFile = $full; break } }
            $item.Sources.Add([pscustomobject]@{ Package = $p; Line = $line; DataFile = $dataFile; Expected = $leaf })
        }
    }

    $lookupArgs = @{ ResourcesPath = $ResourcesPath; EntityMap = $EntityMap }
    if ($PSBoundParameters.ContainsKey('CatalogPath')) { $lookupArgs['CatalogPath'] = $CatalogPath }
    $lookup = Get-DmfPackageLookup @lookupArgs
    $categoryMaps = @{}
    foreach ($p in $used) { $categoryMaps[$p.Name] = Get-DmfTemplateCategoryMap -Folder ([string]$p.TemplateFolder) }

    if (-not $WhatIf -and -not (Test-Path -LiteralPath $OutPath -PathType Container)) { New-Item -ItemType Directory -Path $OutPath -Force | Out-Null }
    $index = Read-DmfPullIndex -Folder $OutPath
    Assert-DmfPullSource -Index $index -Folder $OutPath -Source 'dmf-package' -PathParameter '-OutPath'
    $index.environment = $EnvironmentName
    $index.legalEntity = $le

    # -- 5. Convert ----------------------------------------------------------
    $results = [System.Collections.Generic.List[pscustomobject]]::new()
    foreach ($name in $order) {
        $item = $plan[$name]
        # newest package first ($used is sorted newest first)
        $sources = @(foreach ($p in $used) { foreach ($s in $item.Sources) { if ([object]::ReferenceEquals($s.Package, $p)) { $s } } })
        $withData = @($sources | Where-Object { $null -ne $_.DataFile })
        $src = if ($withData.Count -gt 0) { $withData[0] } else { $sources[0] }
        $templates = @($item.Templates)

        $category = ''
        foreach ($s in $sources) { $cm = $categoryMaps[$s.Package.Name]; if ($cm.ContainsKey($name)) { $category = $cm[$name]; break } }
        $info = Find-DmfPackageEntityInfo -Lookup $lookup -EntityName $name -TargetEntity ([string]$src.Line.TargetEntity)
        if (-not $category -and $info.Category) { $category = $info.Category }

        $r = [pscustomobject]@{
            Package        = $src.Package.Name
            Template       = $src.Package.Template
            Templates      = $templates
            Entity         = $name
            TargetEntity   = $info.Target
            Status         = 'Pulled'
            Reason         = ''
            RecordCount    = 0
            KeyFields      = @()
            Keyless        = $false
            KeyNote        = ''
            EntityCategory = $category
            File           = ''
            Warnings       = @()
        }

        $sourceFormat = ([string]$src.Line.SourceFormat).Trim()
        if ($null -eq $src.DataFile -and $sourceFormat -and $sourceFormat -ine 'EXCEL') {
            $r.Status = 'Unsupported'; $r.Reason = "source format '$sourceFormat' is not read (only Excel data files)"
        } elseif ($null -eq $src.DataFile) {
            $r.Status = 'NoDataFile'
            $r.Reason = "listed in the manifest of $($src.Package.Name) but '$($src.Expected)' is not in the package"
        } else {
            $sw = [System.Diagnostics.Stopwatch]::StartNew()
            try {
                $table = Read-DmfXlsxTable -Path $src.DataFile -SheetName ([string]$src.Line.ExcelSheetName)
                $key = Resolve-DmfPackageKeyFields -KnownKeys @($info.KeyFields) -Columns @($table.Columns) -CompanySpecific $info.CompanySpecific
                $r.RecordCount = $table.RowCount
                $r.KeyFields   = @($key.KeyFields)
                $r.Keyless     = $key.Keyless
                $r.KeyNote     = $key.Note
                $r.Warnings    = @($table.Warnings)
                $file = Join-Path $OutPath (Get-DmfSnapshotFileName -EntityName $name)
                if (-not $WhatIf) {
                    $file = Write-DmfPackageEntitySnapshot -Folder $OutPath -EntityName $name -TargetEntity ([string]$info.Target) `
                        -EnvironmentName $EnvironmentName -LegalEntityId $le -CompanySpecific $info.CompanySpecific -KeyFields @($key.KeyFields) `
                        -SingleRecord $key.SingleRecord -Columns @($table.Columns) -Records @($table.Records) -EntityCategory $category -PulledAt $src.Package.ExportedAt `
                        -ElapsedSeconds $sw.Elapsed.TotalSeconds
                }
                $r.File = $file
            } catch {
                $r.Status = 'Failed'; $r.Reason = "$(Split-Path -Leaf $src.DataFile): $($_.Exception.Message)"
            }
            $sw.Stop()
        }

        # -- index entry (through the pull-index functions) ------------------
        $entryArgs = @{ Index = $index; EntityName = $name; Status = $r.Status; Templates = $templates }
        if ($r.Reason) { $entryArgs['Reason'] = $r.Reason }
        if ($r.Status -eq 'Pulled') { $entryArgs['File'] = (Split-Path -Leaf $r.File); $entryArgs['RecordCount'] = $r.RecordCount }
        Set-DmfPullIndexEntry @entryArgs
        $entry = $index.entities[$name]
        $entry['pulledAt'] = ([DateTime]$src.Package.ExportedAt).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
        if ($category) { $entry['entityCategory'] = $category }
        $entry['source']  = 'dmf-package'
        $entry['package'] = $src.Package.Name
        if ($r.Status -eq 'Pulled' -and $r.Keyless) { $entry['keyless'] = $r.KeyNote }
        if ($r.Status -ne 'Pulled') {
            $stale = Join-Path $OutPath (Get-DmfSnapshotFileName -EntityName $name)
            if (Test-Path -LiteralPath $stale -PathType Leaf) { $r.Warnings = @($r.Warnings) + "an older '$(Split-Path -Leaf $stale)' is still in the output folder and will be compared" }
        }

        $results.Add($r)
        if ($null -ne $OnEntity) { & $OnEntity $r }
    }

    $index.lastRun = [ordered]@{
        startedAt  = $startedAt
        finishedAt = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
        templates  = @($used | ForEach-Object { $_.Template } | Sort-Object -Unique)
        tool       = $Tool
        source     = 'dmf-package'
        packages   = @($used | ForEach-Object { $_.Name } | Sort-Object)
    }
    if (-not $WhatIf) { Write-DmfPullIndex -Folder $OutPath -Index $index }

    return [pscustomobject]@{
        OutPath         = $OutPath
        EnvironmentName = $EnvironmentName
        LegalEntity     = $le
        Packages        = @($packages | Select-Object Name, Folder, Template, LegalEntity, ExportedAt, EntityCount, Status, Reason)
        Entities        = $results.ToArray()
        WhatIf          = [bool]$WhatIf
    }
}
