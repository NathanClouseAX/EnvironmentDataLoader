<#
.SYNOPSIS
    One working directory for every file a run writes.

.DESCRIPTION
    Dot-source this file (after DmfOutput.ps1) to import:

        Get-DmfWorkPath              -- -WorkPath, else $env:DMF_WORKPATH, else $null (full path)
        Get-DmfWorkPathFolder        -- <WorkPath>\<kind> for one kind of output
        Initialize-DmfWorkResources  -- seed <WorkPath>\resources from the repo once
        Get-DmfWorkResourcesDrift    -- templates whose working copy differs from the repo's

    Layout under a work path:

        downloads\<environment>\   DMF export packages (one folder per environment)
        snapshots\<env>\<LE>\      OData pulls and converted DMF packages
        reports\                   HTML / JSON reports and probe results
        logs\                      transcripts
        resources\                 working copy of the repo's resources\ (entity-map.json
                                   updates and captured or generated templates land here)
        temp\                      intermediate files (import zips)

    When no work path is in effect every script keeps its own defaults.  A
    parameter the caller binds explicitly always wins over the work path.

.NOTES
    The Write-* helpers come from DmfOutput.ps1.
#>

$Script:DmfWorkPathEnvVar = 'DMF_WORKPATH'

function Get-DmfWorkPath {
    <#
    .SYNOPSIS  The work path in effect: -WorkPath, else $env:DMF_WORKPATH, else $null.
    .DESCRIPTION
        A blank value counts as not given.  A relative path is resolved
        against the current PowerShell location (not the process directory,
        which PowerShell does not keep in step with Set-Location).  The result
        is a full path without a trailing separator.  Nothing is created.
    .OUTPUTS   [string] or $null
    #>
    param([AllowNull()][AllowEmptyString()][string]$WorkPath)

    $value = $WorkPath
    if ([string]::IsNullOrWhiteSpace($value)) {
        $value = [System.Environment]::GetEnvironmentVariable($Script:DmfWorkPathEnvVar)
    }
    if ([string]::IsNullOrWhiteSpace($value)) { return $null }

    $value = $value.Trim()
    if (-not [System.IO.Path]::IsPathRooted($value)) {
        $value = Join-Path (Get-Location -PSProvider FileSystem).ProviderPath $value
    }
    $full = [System.IO.Path]::GetFullPath($value)
    $root = [System.IO.Path]::GetPathRoot($full)
    if ($full.Length -gt $root.Length) { $full = $full.TrimEnd('\', '/') }
    return $full
}

function Get-DmfWorkPathFolder {
    <#
    .SYNOPSIS  <WorkPath>\<Kind>: the folder for one kind of output.
    .DESCRIPTION
        -Create makes the folder (and the work path) when missing.
    .OUTPUTS   [string]
    #>
    param(
        [Parameter(Mandatory)][string]$WorkPath,
        [Parameter(Mandatory)]
        [ValidateSet('downloads', 'snapshots', 'reports', 'logs', 'resources', 'temp')]
        [string]$Kind,
        [switch]$Create
    )
    $folder = Join-Path $WorkPath $Kind
    if ($Create -and -not (Test-Path -LiteralPath $folder -PathType Container)) {
        New-Item -ItemType Directory -Path $folder -Force | Out-Null
    }
    return $folder
}

function Get-DmfWorkResourcesDrift {
    <#
    .SYNOPSIS  Repo templates whose working copy differs or is missing.
    .DESCRIPTION
        For every template folder (a folder with a Manifest.xml) under
        -SourcePath, compares Manifest.xml, template.json and PackageHeader.xml
        byte for byte with the same folder under -WorkResources.  Folders only
        in the working copy (captured or generated there) and entity-map.json
        are not compared: they are meant to differ.
    .OUTPUTS   [pscustomobject]  Template, Change ('differs' | 'missing')
    #>
    param(
        [Parameter(Mandatory)][string]$WorkResources,
        [Parameter(Mandatory)][string]$SourcePath
    )
    $hash = {
        param([string]$Path)
        if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return '' }
        (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash
    }
    foreach ($dir in @(Get-ChildItem -LiteralPath $SourcePath -Directory | Sort-Object Name)) {
        if (-not (Test-Path -LiteralPath (Join-Path $dir.FullName 'Manifest.xml') -PathType Leaf)) { continue }
        $work = Join-Path $WorkResources $dir.Name
        if (-not (Test-Path -LiteralPath $work -PathType Container)) {
            [pscustomobject]@{ Template = $dir.Name; Change = 'missing' }
            continue
        }
        foreach ($f in 'Manifest.xml', 'template.json', 'PackageHeader.xml') {
            if ((& $hash (Join-Path $dir.FullName $f)) -ne (& $hash (Join-Path $work $f))) {
                [pscustomobject]@{ Template = $dir.Name; Change = 'differs' }
                break
            }
        }
    }
}

function Initialize-DmfWorkResources {
    <#
    .SYNOPSIS  Seeds <WorkPath>\resources from the repo's resources\ once; returns the folder to use.
    .DESCRIPTION
        When <WorkPath>\resources is missing (or an empty folder), the whole
        of -SourcePath is copied into it and the console says so.  A working
        copy that has any content is never overwritten or topped up: it is
        returned as it is, so entity-map.json updates and captured templates
        stay in the work path and out of the repo.  When a template in it
        differs from (or is missing against) the repo's, a warning names
        them, so a run on templates older than the repo's is never silent.

        The copy goes to a staging folder that is renamed into place at the
        end, so an interrupted copy never leaves a half-filled working copy
        that later runs would take as seeded.

        With -WhatIf nothing is copied: the console says the folder would be
        seeded and -SourcePath is returned, which holds exactly what the
        working copy would.

        When -SourcePath does not exist a warning is written and the
        (missing) working folder is returned; the caller's own checks apply.
    .OUTPUTS   [string]
    #>
    param(
        [Parameter(Mandatory)][string]$WorkPath,
        [Parameter(Mandatory)][string]$SourcePath,
        [switch]$WhatIf
    )
    $target = Get-DmfWorkPathFolder -WorkPath $WorkPath -Kind resources
    if (Test-Path -LiteralPath $target -PathType Leaf) {
        throw "Working resources path '$target' is a file; expected a folder."
    }
    $exists = Test-Path -LiteralPath $target -PathType Container
    if ($exists -and @(Get-ChildItem -LiteralPath $target -Force | Select-Object -First 1).Count -gt 0) {
        if (Test-Path -LiteralPath $SourcePath -PathType Container) {
            $drift = @(Get-DmfWorkResourcesDrift -WorkResources $target -SourcePath $SourcePath)
            if ($drift.Count -gt 0) {
                $shown = @($drift | Select-Object -First 8 | ForEach-Object { "$($_.Template) ($($_.Change))" })
                $more  = if ($drift.Count -gt $shown.Count) { ", and $($drift.Count - $shown.Count) more" } else { '' }
                Write-Warn ("$($drift.Count) template(s) in the working resources '$target' differ from the repo's '$SourcePath'; " +
                            "this run uses the working copy: $($shown -join ', ')$more.  Copy the repo's over them to use those.")
            }
        }
        return $target
    }
    if (-not (Test-Path -LiteralPath $SourcePath -PathType Container)) {
        Write-Warn "Resources '$SourcePath' not found; the working copy '$target' was not seeded."
        return $target
    }
    if ($WhatIf) {
        Write-Info "Working resources '$target' would be seeded from '$SourcePath'; this preview reads the source."
        return $SourcePath
    }

    if (-not (Test-Path -LiteralPath $WorkPath -PathType Container)) {
        New-Item -ItemType Directory -Path $WorkPath -Force | Out-Null
    }
    $staging = Join-Path $WorkPath ('resources.seeding-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $staging -Force | Out-Null
    try {
        Get-ChildItem -LiteralPath $SourcePath -Force | Copy-Item -Destination $staging -Recurse -Force
        if ($exists) { Remove-Item -LiteralPath $target -Force }   # empty, checked above
        Move-Item -LiteralPath $staging -Destination $target
    } catch {
        Remove-Item -LiteralPath $staging -Recurse -Force -ErrorAction SilentlyContinue
        throw
    }
    Write-Info "Seeded the working resources '$target' from '$SourcePath'.  Later runs use and update this copy."
    return $target
}


function Initialize-DmfParentFolder {
    <#
    .SYNOPSIS  Creates the folder a file is about to be written to, when it does not exist yet.
    .DESCRIPTION
        An explicit -HtmlPath (or similar) may point into a folder nobody has
        created, for example a reports folder under a new working directory.
        A file name without a folder, or an empty path, is left alone.
    #>
    param([AllowNull()][AllowEmptyString()][string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) { return }
    $dir = Split-Path -Parent $Path
    if ($dir -and -not (Test-Path -LiteralPath $dir -PathType Container)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
}
