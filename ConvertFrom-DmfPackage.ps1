#Requires -Version 5.1
<#
.SYNOPSIS
    Converts expanded DMF export packages into a snapshot folder that
    Compare-EnvironmentData.ps1 can compare -- the same <Entity>.json and
    _pull.json files Invoke-ProjectExport.ps1 -Mode OData writes.

.DESCRIPTION
    Entirely local -- no sign-in, no API calls, no Excel.

    The OData pull only reaches OData-enabled entities; a DMF export
    (Invoke-ProjectExport.ps1 -Mode Dmf) covers every entity of a template,
    including parameters, print management and workflow setup.  This script
    reads the expanded packages of one environment and one company and writes
    one snapshot per entity, so two environments exported the DMF way can be
    compared exactly like two OData pulls:

        .\ConvertFrom-DmfPackage.ps1 -PackagePath C:\DMF\contoso-prod -OutPath C:\DMF\snap\contoso-prod\USMF -LegalEntityId USMF
        .\ConvertFrom-DmfPackage.ps1 -PackagePath C:\DMF\contoso-uat  -OutPath C:\DMF\snap\contoso-uat\USMF  -LegalEntityId USMF
        .\Compare-EnvironmentData.ps1 -Folder1 C:\DMF\snap\contoso-prod\USMF -Folder2 C:\DMF\snap\contoso-uat\USMF

    For every package folder (Manifest.xml + one .xlsx per entity) under
    -PackagePath:
      - the template comes from the manifest's DefinitionGroupName (the export
        project '<template> <LE>') or the folder name
        '<template>-<LE>_<yyyyMMddHHmmss>'; when a template was exported more
        than once, the newest package is used
      - each entity's sheet is read (row 1 = column names, values as text)
      - key fields come from resources/entity-map.json, then
        resources/entity-catalog.json, matched to the column names without
        regard to case; with no usable key the snapshot is keyless and the
        comparison can only report added and removed rows
      - entityCategory comes from the template's template.json
      - an entity listed in a manifest without a data file is recorded in
        _pull.json as NoDataFile, so the comparison reports it as one-sided
        with that reason

    Column names stay as DMF writes them (upper-case staging names), so
    compare DMF snapshots with DMF snapshots.  Mixing them with an OData pull
    of the same entity matches field names without regard to case, but DMF
    and OData do not always expose the same fields.

    Library files (in ./lib/)
    -------------------------
    DmfOutput.ps1           -- Write-* helpers
    DmfTemplate.ps1         -- Read-DmfManifest, Read-TemplateSidecar, ConvertTo-DmfSafeFileName
    DmfPull.ps1             -- snapshot file naming, atomic write, _pull.json
    DmfMetadata.ps1         -- Get-DmfEntityMap
    DmfEntityCatalog.ps1    -- entity catalog lookup
    DmfXlsx.ps1             -- .xlsx reader
    DmfPackageSnapshot.ps1  -- the conversion
    DmfProject.ps1          -- export project naming (maps a package back to its template)
    DmfWorkPath.ps1         -- -WorkPath / DMF_WORKPATH defaults

.PARAMETER PackagePath
    A folder of expanded packages for one environment (the -DownloadPath of
    Invoke-ProjectExport.ps1 -Mode Dmf, or the -DestinationPath of
    Expand-ExportedPackages.ps1), or a single package folder.
    Required, unless a work path is in effect: then it defaults to
    <WorkPath>\downloads\<EnvironmentName>, where Invoke-ProjectExport.ps1
    puts that environment's packages.

.PARAMETER OutPath
    The snapshot folder to write, e.g. C:\DMF\snap\contoso-uat\USMF.  Created
    when missing.  Use one folder per environment and company; an existing
    _pull.json there is merged, as the OData pull does.
    Required, unless a work path is in effect: then it defaults to
    <WorkPath>\snapshots\<EnvironmentName>\<LegalEntityId>.

.PARAMETER ResourcesPath
    Folder holding entity-map.json, entity-catalog.json and the template
    folders (for template.json).  Default: ./resources, or
    <WorkPath>\resources (seeded from ./resources on first use) when a work
    path is in effect.

.PARAMETER LegalEntityId
    Company to convert.  Required when -PackagePath holds packages of more
    than one company (the company is read from the folder names); packages of
    other companies are skipped.  Also required when -PackagePath or -OutPath
    comes from the work path.

.PARAMETER EnvironmentName
    Recorded in the snapshots and _pull.json.  Default: the name of
    -PackagePath (or of its parent for a single package).  Required when
    -PackagePath or -OutPath comes from the work path.

.PARAMETER WorkPath
    Working directory for everything this run reads and writes by default.
    Default: $env:DMF_WORKPATH, else none.  When set, -PackagePath, -OutPath
    and -ResourcesPath become optional and default under it (see above); a
    parameter given explicitly always wins.  Without a work path -PackagePath
    and -OutPath are required as before.

.PARAMETER WhatIf
    Read the packages and report what would be written, without writing
    anything.

.PARAMETER PassThru
    Emit one object per entity: Package, Template, Entity, Status,
    RecordCount, KeyFields, Keyless, File, Reason.

.EXAMPLE
    .\ConvertFrom-DmfPackage.ps1 -PackagePath 'C:\DMF\Downloads\contoso-uat' -OutPath 'C:\DMF\snap\contoso-uat\USMF' -LegalEntityId USMF

.EXAMPLE
    # One package, preview only
    .\ConvertFrom-DmfPackage.ps1 -PackagePath 'C:\DMF\Downloads\010-System-Setup-USMF_20260915080607' -OutPath 'C:\DMF\snap\contoso-uat\USMF' -WhatIf

.EXAMPLE
    # Which entities fell back to a keyless comparison
    .\ConvertFrom-DmfPackage.ps1 -PackagePath 'C:\DMF\contoso-prod' -OutPath 'C:\DMF\snap\contoso-prod\DAT' -LegalEntityId DAT -PassThru |
        Where-Object Keyless | Select-Object Entity, Template

.EXAMPLE
    # Work path: reads C:\DMF\run1\downloads\contoso-uat, writes C:\DMF\run1\snapshots\contoso-uat\USMF
    .\ConvertFrom-DmfPackage.ps1 -WorkPath 'C:\DMF\run1' -EnvironmentName contoso-uat -LegalEntityId USMF
#>
[CmdletBinding()]
param(
    # Required unless a work path is in effect (checked below: a Mandatory
    # attribute cannot depend on -WorkPath or DMF_WORKPATH).
    [ValidateNotNullOrEmpty()]
    [string]$PackagePath,

    [ValidateNotNullOrEmpty()]
    [string]$OutPath,

    [string]$ResourcesPath,

    [string]$LegalEntityId,

    [string]$EnvironmentName,

    [string]$WorkPath,

    [switch]$WhatIf,
    [switch]$PassThru
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

# =============================================================================
#  Load library modules
# =============================================================================
$libPath = Join-Path $PSScriptRoot 'lib'
. (Join-Path $libPath 'DmfOutput.ps1')
. (Join-Path $libPath 'DmfTemplate.ps1')
. (Join-Path $libPath 'DmfPull.ps1')
. (Join-Path $libPath 'DmfMetadata.ps1')
. (Join-Path $libPath 'DmfEntityCatalog.ps1')
. (Join-Path $libPath 'DmfXlsx.ps1')
. (Join-Path $libPath 'DmfPackageSnapshot.ps1')
. (Join-Path $libPath 'DmfProject.ps1')
. (Join-Path $libPath 'DmfWorkPath.ps1')

# =============================================================================
#  Pre-flight
# =============================================================================
# -WorkPath, else DMF_WORKPATH: when either is set, the defaults move under it.
$WorkPath = Get-DmfWorkPath -WorkPath $WorkPath
$missing  = @()
foreach ($p in 'PackagePath', 'OutPath') { if (-not $PSBoundParameters.ContainsKey($p)) { $missing += "-$p" } }
if ($missing.Count -gt 0) {
    if (-not $WorkPath) {
        throw "$($missing -join ' and ') $(if ($missing.Count -gt 1) { 'are' } else { 'is' }) required.  Give $(if ($missing.Count -gt 1) { 'them' } else { 'it' }) explicitly, or set a work path (-WorkPath or `$env:DMF_WORKPATH) together with -EnvironmentName and -LegalEntityId."
    }
    $need = @()
    if (-not $EnvironmentName) { $need += '-EnvironmentName' }
    if (-not $LegalEntityId)   { $need += '-LegalEntityId' }
    if ($need.Count -gt 0) {
        throw "$($need -join ' and ') $(if ($need.Count -gt 1) { 'are' } else { 'is' }) required when $($missing -join ' or ') comes from the work path '$WorkPath': the defaults are downloads\<EnvironmentName> and snapshots\<EnvironmentName>\<LegalEntityId> under it."
    }
    if ($missing -contains '-PackagePath') {
        $PackagePath = Join-Path (Get-DmfWorkPathFolder -WorkPath $WorkPath -Kind downloads) $EnvironmentName
    }
    if ($missing -contains '-OutPath') {
        $OutPath = Get-DmfPullFolder -DataPath (Get-DmfWorkPathFolder -WorkPath $WorkPath -Kind snapshots) -EnvironmentName $EnvironmentName -LegalEntityId $LegalEntityId
    }
}
if (-not (Test-Path -LiteralPath $PackagePath -PathType Container)) { throw "Package path not found: '$PackagePath'" }
$PackagePath = (Resolve-Path -LiteralPath $PackagePath).Path
if (-not $ResourcesPath) {
    $ResourcesPath = if ($WorkPath) { Initialize-DmfWorkResources -WorkPath $WorkPath -SourcePath (Join-Path $PSScriptRoot 'resources') -WhatIf:$WhatIf }
                     else { Join-Path $PSScriptRoot 'resources' }
}
if (-not (Test-Path -LiteralPath $ResourcesPath -PathType Container)) {
    Write-Warn "Resources path '$ResourcesPath' not found: no key fields, categories or template names will be looked up."
    $ResourcesPath = ''
}
$OutPath = [System.IO.Path]::GetFullPath($(if ([System.IO.Path]::IsPathRooted($OutPath)) { $OutPath } else { Join-Path $PWD.Path $OutPath }))

$Script:Version          = '1.0'
$Script:LineWidth        = 80
$Script:TranscriptActive = $false   # no transcript for this local-only script
try {
    $w = $Host.UI.RawUI.BufferSize.Width
    $Script:LineWidth = [Math]::Min(120, [Math]::Max(80, $w))
} catch { <# non-interactive host -- keep default #> }

# =============================================================================
#  1.  Banner
# =============================================================================
$scriptStart = Get-Date
Write-Banner -DryRun:$WhatIf -Title 'D365 F&O DMF Package to Snapshot'
Write-Host ''
Write-Info "Packages   : $PackagePath"
Write-Info "Output     : $OutPath"
Write-Info "Resources  : $(if ($ResourcesPath) { $ResourcesPath } else { '(none)' })"
if ($LegalEntityId)   { Write-Info "Company    : $($LegalEntityId.ToUpperInvariant())" }
if ($EnvironmentName) { Write-Info "Environment: $EnvironmentName" }
if ($WorkPath)        { Write-Info "Work path  : $WorkPath" }
if ($WhatIf) { Write-Warn 'WhatIf active -- no files will be written.' }

# =============================================================================
#  2.  Convert
# =============================================================================
Write-Step 'Reading packages'
$fmt = '  {0,-11} {1,8}  {2}{3}'
$Script:EntityCounter = 0
$printEntity = {
    param($r)
    $Script:EntityCounter++
    if ($Script:EntityCounter -eq 1) {
        Write-Host ''
        Write-Host ($fmt -f 'Status', 'Records', 'Entity', '') -ForegroundColor White
        Write-Host ($fmt -f ('-' * 11), ('-' * 8), ('-' * 40), '') -ForegroundColor DarkGray
    }
    $colour = switch ($r.Status) { 'Pulled' { if ($r.Keyless) { 'Yellow' } else { 'Green' } } 'Failed' { 'Red' } default { 'DarkGray' } }
    $recs = if ($r.Status -eq 'Pulled') { '{0:N0}' -f $r.RecordCount } else { '-' }
    $notes = @()
    if ($r.Status -ne 'Pulled') { $notes += $r.Reason }
    elseif ($r.Keyless)         { $notes += "keyless: $($r.KeyNote)" }
    elseif ($r.KeyNote)         { $notes += $r.KeyNote }
    $notes += @($r.Warnings)
    $noteText = if ($notes.Count -gt 0) { '  -- ' + ($notes -join '; ') } else { '' }
    Write-Host ($fmt -f $r.Status, $recs, $r.Entity, $noteText) -ForegroundColor $colour
}

$convArgs = @{
    PackagePath   = $PackagePath
    OutPath       = $OutPath
    ResourcesPath = $ResourcesPath
    Tool          = "ConvertFrom-DmfPackage.ps1 $($Script:Version)"
    OnEntity      = $printEntity
    WhatIf        = $WhatIf
}
if ($LegalEntityId)   { $convArgs['LegalEntityId']   = $LegalEntityId }
if ($EnvironmentName) { $convArgs['EnvironmentName'] = $EnvironmentName }
$run = Invoke-DmfPackageConversion @convArgs

# =============================================================================
#  3.  Summary
# =============================================================================
$entities = @($run.Entities)
$nPulled  = @($entities | Where-Object { $_.Status -eq 'Pulled' }).Count
$keyless  = @($entities | Where-Object { $_.Status -eq 'Pulled' -and $_.Keyless })
$noData   = @($entities | Where-Object { $_.Status -in 'NoDataFile', 'Unsupported' }).Count
$nFailed  = @($entities | Where-Object { $_.Status -eq 'Failed' }).Count
$records  = 0; foreach ($e in $entities) { $records += [int]$e.RecordCount }

$divider = '=' * $Script:LineWidth
Write-Host ''
Write-Host $divider -ForegroundColor DarkCyan
Write-Host "  Summary  --  $($run.EnvironmentName) / $($run.LegalEntity)  |  $($entities.Count) entities  |  total time: $(Format-Elapsed ((Get-Date) - $scriptStart))" -ForegroundColor Cyan
Write-Host $divider -ForegroundColor DarkCyan
Write-Host ''
Write-Host ('  {0,-12} {1}' -f 'Package', 'Template / note') -ForegroundColor White
foreach ($p in $run.Packages) {
    $colour = switch ($p.Status) { 'Used' { 'Green' } 'Failed' { 'Red' } default { 'DarkGray' } }
    Write-Host ('  {0,-12} {1}  ->  {2}{3}' -f $p.Status, $p.Name, $p.Template, $(if ($p.Reason) { "  -- $($p.Reason)" } else { '' })) -ForegroundColor $colour
}
if ($keyless.Count -gt 0) {
    Write-Host ''
    Write-Warn "$($keyless.Count) entity/entities will be compared keyless (only added / removed rows can be found):"
    foreach ($k in $keyless) { Write-Detail "$($k.Entity) -- $($k.KeyNote)" }
}
Write-Host ''
Write-Host $divider -ForegroundColor DarkCyan
$summary = "  $nPulled converted ($('{0:N0}' -f $records) records)  |  $($keyless.Count) keyless  |  $noData without data  |  $nFailed failed"
Write-Host $summary -ForegroundColor $(if ($nFailed -gt 0) { 'Red' } elseif ($noData + $keyless.Count -gt 0) { 'Yellow' } else { 'Green' })
if ($WhatIf) { Write-Host "  WhatIf: nothing written.  Would write $nPulled snapshot(s) and _pull.json to $OutPath" -ForegroundColor Yellow }
else         { Write-Host "  Snapshots and _pull.json: $OutPath" -ForegroundColor Gray }
Write-Host "  Next: .\Compare-EnvironmentData.ps1 -Folder1 <baseline snapshot folder> -Folder2 '$OutPath'" -ForegroundColor Gray
Write-Host $divider -ForegroundColor DarkCyan
Write-Host ''

if ($PassThru) {
    foreach ($e in $entities) {
        [pscustomobject]@{
            Package     = $e.Package
            Template    = $e.Template
            Entity      = $e.Entity
            Status      = $e.Status
            RecordCount = $e.RecordCount
            KeyFields   = @($e.KeyFields)
            Keyless     = $e.Keyless
            File        = $(if ($e.Status -eq 'Pulled' -and -not $WhatIf) { $e.File } else { '' })
            Reason      = $(if ($e.Reason) { $e.Reason } elseif ($e.Keyless) { $e.KeyNote } else { '' })
        }
    }
}

if ($nFailed -gt 0) { exit 1 }
exit 0
