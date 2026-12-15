#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }
<#
    Unit tests for lib/DmfProject.ps1, plus end-to-end runs of
    Invoke-ProjectExport.ps1 -Mode Dmf with every network call mocked
    (sign-in, Invoke-DmfRequest, the package download).  Nothing leaves the
    machine.
#>
Set-StrictMode -Version Latest

BeforeAll {
    $repoRoot = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
    $libPath  = Join-Path $repoRoot 'lib'
    . (Join-Path $libPath 'DmfOutput.ps1')
    . (Join-Path $libPath 'DmfRequest.ps1')
    . (Join-Path $libPath 'DmfProject.ps1')
    $Script:LineWidth = 80
    $Script:Version   = 'test'

    $baseUrl = 'https://contoso.operations.dynamics.com'
}

Describe 'Get-DmfProjectName' {
    It 'joins the template and the legal entity with one space' {
        Get-DmfProjectName -TemplateId '010 - System Setup' -LegalEntityId 'USMF' | Should -Be '010 - System Setup USMF'
    }
    It 'drops the characters D365 refuses in a data project name' {
        Get-DmfProjectName -TemplateId 'Leave and absence (Multiple leave types per plan - Off)' -LegalEntityId 'USMF' |
            Should -Be 'Leave and absence Multiple leave types per plan - Off USMF'
        Get-DmfProjectName -TemplateId 'A&B: C/D [x] 1.0' -LegalEntityId 'USMF' | Should -Be 'A B C D x 1 0 USMF'
    }
    It 'keeps the On and Off variants distinct' {
        $off = Get-DmfProjectName -TemplateId 'Leave and absence (Multiple leave types per plan - Off)' -LegalEntityId 'USMF'
        $on  = Get-DmfProjectName -TemplateId 'Leave and absence (Multiple leave types per plan - On)'  -LegalEntityId 'USMF'
        $off | Should -Not -Be $on
    }
    It 'shortens the template part to fit 60 characters and keeps the legal entity' {
        $n = Get-DmfProjectName -TemplateId ('x' * 80) -LegalEntityId 'USMF'
        $n.Length | Should -Be 60
        $n        | Should -BeLike '* USMF'
    }
    It 'leaves no trailing space when the legal entity is empty' {
        Get-DmfProjectName -TemplateId '010 - System Setup' -LegalEntityId '' | Should -Be '010 - System Setup'
    }
}

Describe 'Get-DmfProjectUri' {
    It 'escapes the name the way the pre-creation delete always has' {
        Get-DmfProjectUri -BaseUrl "$baseUrl/" -ProjectName '010 - System Setup USMF' |
            Should -Be "$baseUrl/data/DataManagementDefinitionGroups('010%20-%20System%20Setup%20USMF')"
    }
}

Describe 'Get-DmfProjectCleanupAction' {
    It 'removes a project this run created' {
        Get-DmfProjectCleanupAction -Created $true -KeepProject $false | Should -Be 'Remove'
    }
    It 'keeps it with -KeepProject' {
        Get-DmfProjectCleanupAction -Created $true -KeepProject $true | Should -Be 'Keep'
    }
    It 'touches nothing when this run never created one' {
        Get-DmfProjectCleanupAction -Created $false -KeepProject $false | Should -Be 'None'
        Get-DmfProjectCleanupAction -Created $false -KeepProject $true  | Should -Be 'None'
    }
}

Describe 'Invoke-DmfProjectCleanup' {
    BeforeEach {
        Mock Write-Host {}
        Mock Write-Warn {}
    }

    It 'issues one DELETE for the created project and reports ProjectRemoved = $true' {
        Mock Invoke-DmfRequest {}
        $c = Invoke-DmfProjectCleanup -BaseUrl $baseUrl -ProjectName 'T1 USMF' -Headers @{} -Created $true -KeepProject $false
        $c.Action         | Should -Be 'Removed'
        $c.ProjectRemoved | Should -BeTrue
        Should -Invoke Invoke-DmfRequest -Times 1 -Exactly -ParameterFilter {
            $Operation -eq 'RemoveProject' -and $Params.Method -eq 'Delete' -and $Params.Uri -eq "$baseUrl/data/DataManagementDefinitionGroups('T1%20USMF')"
        }
    }

    It 'makes no call with -KeepProject and leaves ProjectRemoved null' {
        Mock Invoke-DmfRequest {}
        $c = Invoke-DmfProjectCleanup -BaseUrl $baseUrl -ProjectName 'T1 USMF' -Headers @{} -Created $true -KeepProject $true
        $c.Action         | Should -Be 'Kept'
        $c.ProjectRemoved | Should -BeNullOrEmpty
        Should -Invoke Invoke-DmfRequest -Times 0 -Exactly
    }

    It 'makes no call when the project was never created' {
        Mock Invoke-DmfRequest {}
        $c = Invoke-DmfProjectCleanup -BaseUrl $baseUrl -ProjectName 'T1 USMF' -Headers @{} -Created $false -KeepProject $false
        $c.Action         | Should -Be 'NotCreated'
        $c.ProjectRemoved | Should -BeNullOrEmpty
        Should -Invoke Invoke-DmfRequest -Times 0 -Exactly
    }

    It 'turns a failed DELETE into a warning and a result, not an exception' {
        Mock Invoke-DmfRequest { throw '[RemoveProject] HTTP 500: Internal Server Error' }
        $c = Invoke-DmfProjectCleanup -BaseUrl $baseUrl -ProjectName 'T1 USMF' -Headers @{} -Created $true -KeepProject $false
        $c.Action         | Should -Be 'RemoveFailed'
        $c.ProjectRemoved | Should -BeFalse
        $c.ProjectRemoved | Should -Not -BeNullOrEmpty
        $c.Reason         | Should -Match 'HTTP 500'
        Should -Invoke Write-Warn -Times 1 -Exactly -ParameterFilter { $m -match "'T1 USMF' could not be removed" }
    }
}

Describe 'Clear-DmfExistingProject' {
    BeforeEach { Mock Write-Host {} }

    It 'deletes a same-named project that already exists' {
        Mock Invoke-DmfRequest { [pscustomobject]@{ Name = 'T1 USMF' } } -ParameterFilter { $Operation -eq 'CheckProject' }
        Mock Invoke-DmfRequest {} -ParameterFilter { $Operation -eq 'DeleteProject' }
        Clear-DmfExistingProject -BaseUrl $baseUrl -ProjectName 'T1 USMF' -Headers @{} | Should -BeTrue
        Should -Invoke Invoke-DmfRequest -Times 1 -Exactly -ParameterFilter { $Operation -eq 'DeleteProject' -and $Params.Method -eq 'Delete' }
    }

    It 'does nothing when D365 answers 404 or 400' {
        foreach ($code in 404, 400) {
            Mock Invoke-DmfRequest { throw "[CheckProject] HTTP $code" } -ParameterFilter { $Operation -eq 'CheckProject' }
            Mock Invoke-DmfRequest {} -ParameterFilter { $Operation -eq 'DeleteProject' }
            Clear-DmfExistingProject -BaseUrl $baseUrl -ProjectName 'T1 USMF' -Headers @{} | Should -BeFalse
        }
        Should -Invoke Invoke-DmfRequest -Times 0 -Exactly -ParameterFilter { $Operation -eq 'DeleteProject' }
    }

    It 'rethrows any other failure' {
        Mock Invoke-DmfRequest { throw '[CheckProject] HTTP 401: Unauthorized' } -ParameterFilter { $Operation -eq 'CheckProject' }
        { Clear-DmfExistingProject -BaseUrl $baseUrl -ProjectName 'T1 USMF' -Headers @{} } | Should -Throw '*HTTP 401*'
    }
}

Describe 'Get-DmfProjectLeftover and Format-DmfProjectLeftover' {
    BeforeAll {
        $cleanups = @(
            [pscustomobject]@{ ProjectName = 'A USMF'; Action = 'Removed';      ProjectRemoved = $true;  Reason = '' }
            [pscustomobject]@{ ProjectName = 'B USMF'; Action = 'RemoveFailed'; ProjectRemoved = $false; Reason = 'HTTP 500' }
            [pscustomobject]@{ ProjectName = 'C USMF'; Action = 'Kept';         ProjectRemoved = $null;  Reason = 'kept with -KeepProject' }
            [pscustomobject]@{ ProjectName = 'D USMF'; Action = 'NotCreated';   ProjectRemoved = $null;  Reason = '' }
            [pscustomobject]@{ ProjectName = 'E USMF'; Action = 'RemoveFailed'; ProjectRemoved = $false; Reason = 'HTTP 409: in use' }
        )
    }

    It 'lists only the projects whose delete failed, in run order' {
        @(Get-DmfProjectLeftover -Cleanups $cleanups).ProjectName | Should -Be @('B USMF', 'E USMF')
    }

    It 'adds the kept ones with -IncludeKept' {
        @(Get-DmfProjectLeftover -Cleanups $cleanups -IncludeKept).ProjectName | Should -Be @('B USMF', 'C USMF', 'E USMF')
    }

    It 'names each failed project with its reason' {
        $lines = @(Format-DmfProjectLeftover -Cleanups $cleanups -EnvironmentUrl $baseUrl)
        $lines.Count | Should -Be 3
        $lines[0]    | Should -Match "^2 data project\(s\) created by this run could not be removed in $([regex]::Escape($baseUrl))"
        $lines[1]    | Should -Be "  'B USMF' -- HTTP 500"
        $lines[2]    | Should -Be "  'E USMF' -- HTTP 409: in use"
    }

    It 'returns nothing when no delete failed' {
        @(Format-DmfProjectLeftover -Cleanups @($cleanups[0], $cleanups[2])).Count | Should -Be 0
        @(Format-DmfProjectLeftover -Cleanups @()).Count                          | Should -Be 0
    }
}

# =============================================================================
#  Invoke-ProjectExport.ps1 -Mode Dmf, end to end with the network mocked
# =============================================================================
Describe 'Invoke-ProjectExport.ps1 project lifecycle' {
    BeforeAll {
        # Mock needs the commands to exist; the script dot-sources the same
        # files again, and the mocks still win over its copies.
        . (Join-Path $libPath 'DmfAuth.ps1')
        $scriptPath = Join-Path $repoRoot 'Invoke-ProjectExport.ps1'
        $fixtures   = Join-Path $repoRoot 'tests\fixtures\manifests'
        $tempRoot   = Join-Path ([System.IO.Path]::GetTempPath()) ("DmfProjectTests_" + [guid]::NewGuid().ToString('N'))
        New-Item -ItemType Directory -Path $tempRoot -Force | Out-Null

        # A package zip the mocked download hands back.
        $pkgSrc = Join-Path $tempRoot 'pkgsrc'
        New-Item -ItemType Directory -Path $pkgSrc -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $pkgSrc 'Manifest.xml') -Value '<DataManagementPackageManifest />'
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        # Shared with the mock bodies, which run from inside the script where
        # the test's $script: scope is not visible; removed in AfterAll.
        $global:DmfProjectTestState = @{}
        $T = $global:DmfProjectTestState
        $T.PackageZip = Join-Path $tempRoot 'package.zip'
        [System.IO.Compression.ZipFile]::CreateFromDirectory($pkgSrc, $T.PackageZip)

        function Invoke-TestExport {
            param([hashtable]$Extra = @{})
            $downloads = Join-Path $tempRoot ([guid]::NewGuid().ToString('N'))
            $p = @{
                EnvironmentUrl      = 'https://contoso.operations.dynamics.com'
                TenantId            = 'contoso.onmicrosoft.com'
                LegalEntityId       = 'USMF'
                TemplateName        = 'minimal-utf8'
                ResourcesPath       = $fixtures
                DownloadPath        = $downloads
                LogPath             = ''
                PollIntervalSeconds = 5
                Force               = $true
                PassThru            = $true
            }
            foreach ($k in $Extra.Keys) { $p[$k] = $Extra[$k] }
            # The script only calls exit on failure; clear what a previous run left.
            $global:LASTEXITCODE = 0
            $out = @(& $scriptPath @p)
            [pscustomobject]@{ Result = @($out | Where-Object { $_ -isnot [string] })[0]; ExitCode = $LASTEXITCODE }
        }
    }

    AfterAll {
        if (Test-Path $tempRoot) { Remove-Item $tempRoot -Recurse -Force -ErrorAction SilentlyContinue }
        Remove-Variable -Name DmfProjectTestState -Scope Global -ErrorAction SilentlyContinue
    }

    BeforeEach {
        $T = $global:DmfProjectTestState
        $T.Ops          = [System.Collections.Generic.List[string]]::new()
        $T.ExportStatus = 'Succeeded'
        $T.ProjectFound = $false
        $T.RemoveFails  = $false

        Mock Write-Host {}
        Mock Write-Info {}
        Mock Write-Warn {}
        Mock Write-Detail {}
        Mock Write-Progress {}
        Mock Start-Sleep {}
        Mock Start-Transcript {}
        Mock Connect-DmfEnvironment { [pscustomobject]@{ PSTypeName = 'Dmf.Session'; EnvironmentName = 'contoso'; EnvironmentUrl = 'https://contoso.operations.dynamics.com' } }
        Mock Get-DmfAuthHeaders { @{ Authorization = 'Bearer test' } }
        Mock Test-DmfTokenExpiry { $true }
        Mock Invoke-DmfDownload {
            $T = $global:DmfProjectTestState
            $T.Ops.Add('Download')
            Copy-Item -LiteralPath $T.PackageZip -Destination $OutFile -Force
        }
        Mock Invoke-DmfRequest {
            $T  = $global:DmfProjectTestState
            $op = if ($Operation -like 'AddEntity*') { 'AddEntity' } else { $Operation }
            $T.Ops.Add($op)
            switch ($op) {
                'CheckProject'              { if ($T.ProjectFound) { return [pscustomobject]@{ Name = 'x' } }; throw '[CheckProject] HTTP 404: Not Found' }
                'ExportToPackage'           { return [pscustomobject]@{ value = 'exec-0001' } }
                'GetExecutionSummaryStatus' { return [pscustomobject]@{ value = $T.ExportStatus } }
                'GetExportedPackageUrl'     { return [pscustomobject]@{ value = 'https://contoso.blob.core.windows.net/pkg.zip' } }
                'RemoveProject'             { if ($T.RemoveFails) { throw '[RemoveProject] HTTP 500: Internal Server Error' } }
            }
        }
    }

    It 'removes the project once, after the download' {
        $r = Invoke-TestExport
        $r.Result.Status         | Should -Be 'Succeeded'
        $r.Result.ProjectRemoved | Should -BeTrue
        $r.Result.DownloadedTo   | Should -Not -Be '-'
        @($T.Ops | Where-Object { $_ -eq 'RemoveProject' }).Count | Should -Be 1
        $T.Ops.IndexOf('RemoveProject') | Should -BeGreaterThan $T.Ops.IndexOf('Download')
        $T.Ops[$T.Ops.Count - 1]   | Should -Be 'RemoveProject'
        Should -Invoke Invoke-DmfRequest -Times 1 -Exactly -ParameterFilter {
            $Operation -eq 'RemoveProject' -and $Params.Method -eq 'Delete' -and
            $Params.Uri -eq "https://contoso.operations.dynamics.com/data/DataManagementDefinitionGroups('minimal-utf8%20USMF')"
        }
        $r.ExitCode | Should -Be 0
    }

    It 'removes the project after the URL when -DownloadPath is empty' {
        $r = Invoke-TestExport -Extra @{ DownloadPath = '' }
        $r.Result.ProjectRemoved | Should -BeTrue
        $T.Ops -contains 'Download' | Should -BeFalse
        $T.Ops.IndexOf('RemoveProject') | Should -BeGreaterThan $T.Ops.IndexOf('GetExportedPackageUrl')
    }

    It '-NoDelete creates, exports and keeps the project, and never issues a DELETE' {
        $r = Invoke-TestExport -Extra @{ NoDelete = $true }
        $r.Result.Status         | Should -Be 'Succeeded'
        $r.Result.ProjectRemoved | Should -BeNullOrEmpty
        $T.Ops -contains 'CreateProject' | Should -BeTrue
        $T.Ops -contains 'Download'      | Should -BeTrue
        Should -Invoke Invoke-DmfRequest -Times 0 -Exactly -ParameterFilter { $Params.Method -eq 'Delete' }
    }

    It '-NoDelete skips a template whose project name already exists, without deleting or creating anything' {
        $T.ProjectFound = $true
        $r = Invoke-TestExport -Extra @{ NoDelete = $true }
        $r.Result.Status | Should -Be 'ProjectExists'
        $T.Ops -contains 'CheckProject'    | Should -BeTrue
        $T.Ops -contains 'CreateProject'   | Should -BeFalse
        $T.Ops -contains 'ExportToPackage' | Should -BeFalse
        Should -Invoke Invoke-DmfRequest -Times 0 -Exactly -ParameterFilter { $Params.Method -eq 'Delete' -or $Params.Method -eq 'Post' }
    }

    It 'leaves the project in place with -KeepProject' {
        $r = Invoke-TestExport -Extra @{ KeepProject = $true }
        $r.Result.Status         | Should -Be 'Succeeded'
        $r.Result.ProjectRemoved | Should -BeNullOrEmpty
        $T.Ops -contains 'RemoveProject' | Should -BeFalse
        Should -Invoke Write-Info -ParameterFilter { $m -like '*kept in the environment (-KeepProject)*minimal-utf8 USMF*' }
    }

    It 'still removes the project when the export fails' {
        $T.ExportStatus = 'Failed'
        $r = Invoke-TestExport
        $r.Result.Status         | Should -Be 'Failed'
        $r.Result.ExecutionId    | Should -Be 'exec-0001'
        $r.Result.ProjectRemoved | Should -BeTrue
        $T.Ops -contains 'GetExportedPackageUrl' | Should -BeFalse
        $T.Ops[$T.Ops.Count - 1] | Should -Be 'RemoveProject'
        $r.ExitCode | Should -Be 1
    }

    It 'still removes the project when the export times out' {
        # Every bare Get-Date is ten minutes later than the last, so the
        # one-minute deadline passes before the first poll.
        $T.Clock = [datetime]::Now
        Mock Get-Date { $T = $global:DmfProjectTestState; $T.Clock = $T.Clock.AddMinutes(10); $T.Clock } -ParameterFilter { -not $Format }
        Mock Get-Date { [datetime]::Now.ToString($Format) } -ParameterFilter { [bool]$Format }
        $r = Invoke-TestExport -Extra @{ TimeoutMinutes = 1 }
        $r.Result.Status         | Should -Be 'TimedOut'
        $r.Result.ExecutionId    | Should -Be 'exec-0001'
        $r.Result.ProjectRemoved | Should -BeTrue
        $T.Ops -contains 'GetExecutionSummaryStatus' | Should -BeFalse
        $T.Ops[$T.Ops.Count - 1] | Should -Be 'RemoveProject'
    }

    It 'warns, lists the project at the end, and keeps the template Succeeded when the delete fails' {
        $T.RemoveFails = $true
        $r = Invoke-TestExport
        $r.Result.Status         | Should -Be 'Succeeded'
        $r.Result.ProjectRemoved | Should -BeFalse
        $r.Result.ProjectRemoved | Should -Not -BeNullOrEmpty
        $r.ExitCode              | Should -Be 0
        Should -Invoke Write-Warn   -Times 1 -Exactly -ParameterFilter { $m -like "*'minimal-utf8 USMF' could not be removed*HTTP 500*" }
        Should -Invoke Write-Warn   -Times 1 -Exactly -ParameterFilter { $m -like '1 data project(s) created by this run could not be removed*' }
        Should -Invoke Write-Detail -Times 1 -Exactly -ParameterFilter { $m -eq "  'minimal-utf8 USMF' -- [RemoveProject] HTTP 500: Internal Server Error" }
    }

    It 'still deletes a same-named project before creating its own, then removes its own' {
        $T.ProjectFound = $true
        $r = Invoke-TestExport
        $r.Result.ProjectRemoved | Should -BeTrue
        $T.Ops.IndexOf('DeleteProject') | Should -BeLessThan $T.Ops.IndexOf('CreateProject')
        @($T.Ops | Where-Object { $_ -eq 'DeleteProject' }).Count | Should -Be 1
        @($T.Ops | Where-Object { $_ -eq 'RemoveProject' }).Count | Should -Be 1
    }

    It 'touches no project when creation fails' {
        Mock Invoke-DmfRequest { throw '[CreateProject] HTTP 403: Forbidden' } -ParameterFilter { $Operation -eq 'CreateProject' }
        $r = Invoke-TestExport
        $r.Result.Status         | Should -Be 'Error'
        $r.Result.ProjectRemoved | Should -BeNullOrEmpty
        $T.Ops -contains 'RemoveProject' | Should -BeFalse
    }

    It 'removes the project when no entity could be added' {
        Mock Invoke-DmfRequest { throw '[AddEntity] HTTP 400: entity not found' } -ParameterFilter { $Operation -like 'AddEntity*' }
        $r = Invoke-TestExport
        $r.Result.Status         | Should -Be 'Error'
        $r.Result.ProjectRemoved | Should -BeTrue
        $T.Ops -contains 'ExportToPackage' | Should -BeFalse
    }
}
