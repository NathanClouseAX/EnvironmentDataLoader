<#
.SYNOPSIS
    Lifecycle of the DMF data projects Invoke-ProjectExport.ps1 creates.

.DESCRIPTION
    Dot-source this file (after DmfOutput.ps1 and DmfRequest.ps1) to import:

        Get-DmfProjectName           -- "<TemplateId> <LegalEntityId>"
        Get-DmfProjectUri            -- DataManagementDefinitionGroups('<encoded name>')
        Get-DmfProjectCleanupAction  -- Remove / Keep / None for one project
        Clear-DmfExistingProject     -- delete a same-named project before creating one
        Invoke-DmfProjectCleanup     -- remove (or keep) the project this run created
        Get-DmfProjectLeftover       -- projects of this run still in the environment
        Format-DmfProjectLeftover    -- end-of-run lines naming them

    A data project is removed only when this run created it: the decision is
    made from the run's own "created" flag, never from a list of projects in
    the environment, so a project made by someone else is never touched.

.NOTES
    Invoke-DmfRequest (DmfRequest.ps1) carries every call, so retry, throttling
    and token refresh apply.  The Write-* helpers come from DmfOutput.ps1.
#>

function Get-DmfProjectName {
    <#
    .SYNOPSIS  Name of the export project built for a template and legal entity.
    .DESCRIPTION
        "<TemplateId> <LegalEntityId>", made acceptable to D365: the
        characters DMFEntityBase::checkForSpecialCharacters rejects
        (\ ! " ' # $ % & ( ) * + , . / : ; < = > ? @ [ ] ^ | ~) become spaces,
        runs of spaces collapse to one (so the package-name rule still finds
        the template folder), and the template part is shortened so
        the whole name fits DMFDefinitionGroupName (60 characters).  A name
        that breaks either rule is refused when the project is created
        ("Data project name ... contains illegal character").
    .OUTPUTS   [string]
    #>
    param(
        [Parameter(Mandatory)][string]$TemplateId,
        [Parameter(Mandatory)][AllowEmptyString()][string]$LegalEntityId
    )
    $maxLength = 60
    $clean = {
        param([string]$Text)
        (($Text -replace '[\\!"''#$%&()*+,./:;<=>?@\[\]^|~]', ' ') -replace '\s+', ' ').Trim()
    }
    $template = & $clean $TemplateId
    $entity   = & $clean $LegalEntityId
    $suffix   = if ($entity) { " $entity" } else { '' }
    $room     = $maxLength - $suffix.Length
    if ($template.Length -gt $room) { $template = $template.Substring(0, [Math]::Max(0, $room)).TrimEnd() }
    return "$template$suffix"
}

function Get-DmfProjectUri {
    <#
    .SYNOPSIS  Entity URI of one data project: /data/DataManagementDefinitionGroups('<name>').
    .DESCRIPTION
        The name is escaped with [Uri]::EscapeDataString, the encoding the
        script has always used for the pre-creation check and delete.
    .OUTPUTS   [string]
    #>
    param(
        [Parameter(Mandatory)][string]$BaseUrl,
        [Parameter(Mandatory)][string]$ProjectName
    )
    $encoded = [System.Uri]::EscapeDataString($ProjectName)
    return "$($BaseUrl.TrimEnd('/'))/data/DataManagementDefinitionGroups('$encoded')"
}

function Get-DmfProjectCleanupAction {
    <#
    .SYNOPSIS  What to do with a template's project once its export is over.
    .OUTPUTS   [string]  'Remove' (this run created it), 'Keep' (-KeepProject),
               'None' (this run never created one, so there is nothing of ours to touch).
    #>
    param(
        [bool]$Created,
        [bool]$KeepProject
    )
    if (-not $Created) { return 'None' }
    if ($KeepProject)  { return 'Keep' }
    return 'Remove'
}

function Test-DmfProjectExists {
    <#
    .SYNOPSIS
        True when a data project with the given name exists (GET only).
    .DESCRIPTION
        D365 answers a missing record with 404 or 400.  Any other failure is
        rethrown.
    #>
    param(
        [Parameter(Mandatory)][string]$BaseUrl,
        [Parameter(Mandatory)][string]$ProjectName,
        [hashtable]$Headers
    )
    try {
        Invoke-DmfRequest -Operation 'CheckProject' -Params @{
            Method  = 'Get'
            Uri     = (Get-DmfProjectUri -BaseUrl $BaseUrl -ProjectName $ProjectName)
            Headers = $Headers
        } | Out-Null
        return $true
    }
    catch {
        # 404 = standard not-found; 400 = D365 also uses this when record is missing
        if ($_ -match 'HTTP 404' -or $_ -match 'HTTP 400') { return $false }
        throw
    }
}

function Clear-DmfExistingProject {
    <#
    .SYNOPSIS
        Deletes a data project with the given name if one exists, so a fresh one
        can be created under that name.
    .DESCRIPTION
        Checks first (GET); D365 answers a missing record with 404 or 400.  Any
        other failure is rethrown.
    .OUTPUTS   [bool]  $true when a project was found and deleted.
    #>
    param(
        [Parameter(Mandatory)][string]$BaseUrl,
        [Parameter(Mandatory)][string]$ProjectName,
        [hashtable]$Headers
    )

    $uri    = Get-DmfProjectUri -BaseUrl $BaseUrl -ProjectName $ProjectName
    $exists = $false
    try {
        Invoke-DmfRequest -Operation 'CheckProject' -Params @{
            Method  = 'Get'
            Uri     = $uri
            Headers = $Headers
        } | Out-Null
        $exists = $true
    }
    catch {
        # 404 = standard not-found; 400 = D365 also uses this when record is missing
        if ($_ -match 'HTTP 404' -or $_ -match 'HTTP 400') {
            Write-Info 'No existing project -- will create fresh.'
        } else {
            throw
        }
    }

    if (-not $exists) { return $false }

    # Piped to Out-Null: a DELETE returns an empty body, and without this that
    # empty string would be the first object on the caller's pipeline.
    Invoke-DmfRequest -Operation 'DeleteProject' -Params @{
        Method  = 'Delete'
        Uri     = $uri
        Headers = $Headers
    } | Out-Null
    Write-Info 'Deleted existing project.'
    return $true
}

function Invoke-DmfProjectCleanup {
    <#
    .SYNOPSIS
        Removes the data project this run created for a template, or records
        that it was kept or never created.
    .DESCRIPTION
        A failed DELETE is reported as a warning and returned, never thrown:
        the template's own status does not depend on it.
    .OUTPUTS
        [pscustomobject]  ProjectName, Action ('Removed' | 'RemoveFailed' | 'Kept' | 'NotCreated'),
                          ProjectRemoved ($true | $false | $null), Reason
    #>
    param(
        [Parameter(Mandatory)][string]$BaseUrl,
        [Parameter(Mandatory)][string]$ProjectName,
        [hashtable]$Headers,
        [bool]$Created,
        [bool]$KeepProject,
        [string]$KeepReason = '-KeepProject'
    )

    $result = [pscustomobject]@{
        ProjectName    = $ProjectName
        Action         = 'NotCreated'
        ProjectRemoved = $null
        Reason         = ''
    }

    switch (Get-DmfProjectCleanupAction -Created $Created -KeepProject $KeepProject) {
        'None' {
            return $result
        }
        'Keep' {
            $result.Action = 'Kept'
            $result.Reason = "kept with $KeepReason"
            Write-Info "Project kept ($KeepReason): $ProjectName"
            return $result
        }
    }

    Write-Step "Removing export project  '$ProjectName'"
    try {
        Invoke-DmfRequest -Operation 'RemoveProject' -Params @{
            Method  = 'Delete'
            Uri     = (Get-DmfProjectUri -BaseUrl $BaseUrl -ProjectName $ProjectName)
            Headers = $Headers
        } | Out-Null
        $result.Action         = 'Removed'
        $result.ProjectRemoved = $true
        Write-Info 'Project removed.'
    }
    catch {
        $result.Action         = 'RemoveFailed'
        $result.ProjectRemoved = $false
        $result.Reason         = $_.Exception.Message
        Write-Warn "Project '$ProjectName' could not be removed: $($result.Reason)"
    }
    return $result
}

function Get-DmfProjectLeftover {
    <#
    .SYNOPSIS  The projects this run created that are still in the environment.
    .DESCRIPTION
        By default only the ones a DELETE failed for; -IncludeKept adds the ones
        left on purpose with -KeepProject.  NotCreated and Removed never appear.
    .OUTPUTS   The cleanup objects of Invoke-DmfProjectCleanup, in run order.
    #>
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Cleanups,
        [switch]$IncludeKept
    )
    $wanted = if ($IncludeKept) { @('RemoveFailed', 'Kept') } else { @('RemoveFailed') }
    return @($Cleanups | Where-Object { $null -ne $_ -and $_.Action -in $wanted })
}

function Format-DmfProjectLeftover {
    <#
    .SYNOPSIS  End-of-run lines naming each project that could not be removed, with the reason.
    .OUTPUTS   [string[]]  Empty when every project of the run was removed or kept.
    #>
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Cleanups,
        [string]$EnvironmentUrl
    )
    $failed = @(Get-DmfProjectLeftover -Cleanups $Cleanups)
    if ($failed.Count -eq 0) { return @() }

    $where = if ($EnvironmentUrl) { " in $EnvironmentUrl" } else { '' }
    $lines = [System.Collections.Generic.List[string]]::new()
    $lines.Add("$($failed.Count) data project(s) created by this run could not be removed$where.  Delete them by hand (Data management > Data projects):")
    foreach ($f in $failed) { $lines.Add("  '$($f.ProjectName)' -- $($f.Reason)") }
    return $lines.ToArray()
}
