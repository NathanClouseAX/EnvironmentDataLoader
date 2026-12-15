#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }
<#
    Unit tests for lib/DmfWorkPath.ps1, plus the -WorkPath / DMF_WORKPATH
    defaults of every script.  Every script run is offline: local fixtures,
    -WhatIf, or a sign-in mocked to fail before any request is made.  Nothing
    leaves the machine.
#>
Set-StrictMode -Version Latest

BeforeAll {
    $repoRoot = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
    $libPath  = Join-Path $repoRoot 'lib'
    # Mock needs the commands to exist; the scripts dot-source the same files
    # again, and the mocks still win over their copies.
    . (Join-Path $libPath 'DmfOutput.ps1')
    . (Join-Path $libPath 'DmfRequest.ps1')
    . (Join-Path $libPath 'DmfAuth.ps1')
    . (Join-Path $libPath 'DmfWorkPath.ps1')
    . (Join-Path $repoRoot 'tests\fixtures\packages\New-TestPackage.ps1')
    $Script:LineWidth = 80
    $Script:Version   = 'test'

    $fixtureData = Join-Path $repoRoot 'tests\fixtures\data'
    $fixtureA    = Join-Path $fixtureData 'env-a\USMF'
    $fixtureB    = Join-Path $fixtureData 'env-b\USMF'
    $manifests   = Join-Path $repoRoot 'tests\fixtures\manifests'
    $envUrl      = 'https://contoso.operations.dynamics.com'
    $tenant      = 'contoso.onmicrosoft.com'

    # A DMF_WORKPATH set on this machine must not leak into the tests.
    $savedWorkPathEnv = $env:DMF_WORKPATH
    Remove-Item Env:DMF_WORKPATH -ErrorAction SilentlyContinue

    # Runs a repo script in-process and returns its host output as text lines.
    function Invoke-TestScript {
        param([Parameter(Mandatory)][string]$Name, [hashtable]$Params = @{})
        $global:LASTEXITCODE = 0
        @(& (Join-Path $repoRoot $Name) @Params 6>&1 | ForEach-Object { "$_" })
    }

    # A new, empty folder under $TestDrive.
    function New-TestFolder {
        param([string]$Name = 'f')
        $p = Join-Path $TestDrive ("$Name-" + [guid]::NewGuid().ToString('N').Substring(0, 8))
        New-Item -ItemType Directory -Path $p -Force | Out-Null
        return $p
    }

    # Paths (relative to -Root) of every file under -Root.
    function Get-TestFiles {
        param([string]$Root)
        if (-not (Test-Path -LiteralPath $Root)) { return @() }
        @(Get-ChildItem -LiteralPath $Root -Recurse -File -Force | ForEach-Object { $_.FullName.Substring($Root.Length).TrimStart('\') })
    }

    # A working copy that already has content, so the scripts use it as it
    # is instead of copying the whole repo resources\ in.
    function New-TestWorkResources {
        param([Parameter(Mandatory)][string]$WorkPath)
        $res = Join-Path $WorkPath 'resources'
        New-Item -ItemType Directory -Path $res -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $res 'marker.txt') -Value 'working copy'
        return $res
    }
}

AfterAll {
    if ($null -ne $savedWorkPathEnv) { $env:DMF_WORKPATH = $savedWorkPathEnv }
    else { Remove-Item Env:DMF_WORKPATH -ErrorAction SilentlyContinue }
}

# =============================================================================
#  Helpers
# =============================================================================
Describe 'Get-DmfWorkPath' {
    AfterEach { Remove-Item Env:DMF_WORKPATH -ErrorAction SilentlyContinue }

    It 'is $null with neither the parameter nor DMF_WORKPATH' {
        $null -eq (Get-DmfWorkPath) | Should -BeTrue
        $null -eq (Get-DmfWorkPath -WorkPath '') | Should -BeTrue
        $null -eq (Get-DmfWorkPath -WorkPath '   ') | Should -BeTrue
    }

    It 'takes the parameter' {
        Get-DmfWorkPath -WorkPath 'C:\DMF\run1' | Should -Be 'C:\DMF\run1'
    }

    It 'prefers the parameter to DMF_WORKPATH' {
        $env:DMF_WORKPATH = 'C:\DMF\from-env'
        Get-DmfWorkPath -WorkPath 'C:\DMF\run1' | Should -Be 'C:\DMF\run1'
    }

    It 'falls back to DMF_WORKPATH when the parameter is omitted or blank' {
        $env:DMF_WORKPATH = 'C:\DMF\from-env'
        Get-DmfWorkPath | Should -Be 'C:\DMF\from-env'
        Get-DmfWorkPath -WorkPath '' | Should -Be 'C:\DMF\from-env'
    }

    It 'resolves a relative parameter against the current location' {
        Push-Location -LiteralPath $TestDrive
        try {
            Get-DmfWorkPath -WorkPath 'run1' | Should -Be ([System.IO.Path]::GetFullPath((Join-Path $TestDrive 'run1')))
            Get-DmfWorkPath -WorkPath '.\a\..\run2\' | Should -Be ([System.IO.Path]::GetFullPath((Join-Path $TestDrive 'run2')))
        } finally { Pop-Location }
    }

    It 'resolves a relative DMF_WORKPATH the same way' {
        $env:DMF_WORKPATH = 'from-env'
        Push-Location -LiteralPath $TestDrive
        try { Get-DmfWorkPath | Should -Be ([System.IO.Path]::GetFullPath((Join-Path $TestDrive 'from-env'))) }
        finally { Pop-Location }
    }

    It 'drops a trailing separator but keeps a drive root' {
        Get-DmfWorkPath -WorkPath 'C:\DMF\run1\' | Should -Be 'C:\DMF\run1'
        Get-DmfWorkPath -WorkPath 'C:\' | Should -Be 'C:\'
    }

    It 'creates nothing' {
        $p = Join-Path $TestDrive 'not-created'
        [void](Get-DmfWorkPath -WorkPath $p)
        Test-Path -LiteralPath $p | Should -BeFalse
    }
}

Describe 'Get-DmfWorkPathFolder' {
    It 'returns the work path joined with the kind, without creating it' {
        $wp = Join-Path $TestDrive 'folder-wp'
        foreach ($k in 'downloads', 'snapshots', 'reports', 'logs', 'resources', 'temp') {
            Get-DmfWorkPathFolder -WorkPath $wp -Kind $k | Should -Be (Join-Path $wp $k)
        }
        Test-Path -LiteralPath $wp | Should -BeFalse
    }

    It 'creates the folder (and the work path) with -Create' {
        $wp = Join-Path $TestDrive 'folder-create'
        $f = Get-DmfWorkPathFolder -WorkPath $wp -Kind reports -Create
        Test-Path -LiteralPath $f -PathType Container | Should -BeTrue
    }

    It 'rejects an unknown kind' {
        { Get-DmfWorkPathFolder -WorkPath $TestDrive -Kind 'data' } | Should -Throw
    }
}

Describe 'Initialize-DmfParentFolder' {
    It 'creates the missing folders of a file path, and nothing for a bare name or an empty path' {
        $root = New-TestFolder 'parent'
        $file = Join-Path $root 'a\b\report.html'
        Initialize-DmfParentFolder -Path $file
        Test-Path -LiteralPath (Join-Path $root 'a\b') -PathType Container | Should -BeTrue
        Test-Path -LiteralPath $file | Should -BeFalse
        { Initialize-DmfParentFolder -Path 'report.html' } | Should -Not -Throw
        { Initialize-DmfParentFolder -Path '' } | Should -Not -Throw
    }
}

Describe 'Initialize-DmfWorkResources' {
    BeforeEach {
        Mock Write-Info {}
        Mock Write-Warn {}
        $src = New-TestFolder 'src'
        New-Item -ItemType Directory -Path (Join-Path $src '010 - Test Setup') -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $src '010 - Test Setup\Manifest.xml') -Value '<DataManagementPackageManifest />'
        Set-Content -LiteralPath (Join-Path $src 'entity-map.json') -Value 'v1'
        $wp = New-TestFolder 'wp'
    }

    It 'copies the source into the work path resources folder and says so' {
        $r = Initialize-DmfWorkResources -WorkPath $wp -SourcePath $src
        $r | Should -Be (Join-Path $wp 'resources')
        (Get-TestFiles $r | Sort-Object) -join '|' | Should -Be ((Get-TestFiles $src | Sort-Object) -join '|')
        Should -Invoke Write-Info -Times 1 -Exactly -ParameterFilter { $m -like "Seeded the working resources*$src*" }
        @(Get-ChildItem -LiteralPath $wp -Force | ForEach-Object Name) -join ',' | Should -Be 'resources'
    }

    It 'never overwrites or tops up an existing working copy' {
        $r = Initialize-DmfWorkResources -WorkPath $wp -SourcePath $src
        Set-Content -LiteralPath (Join-Path $r 'entity-map.json') -Value 'edited in the work path'
        Set-Content -LiteralPath (Join-Path $src 'entity-map.json') -Value 'v2'
        Set-Content -LiteralPath (Join-Path $src 'new.json') -Value 'new'
        $again = Initialize-DmfWorkResources -WorkPath $wp -SourcePath $src
        $again | Should -Be $r
        (Get-Content -LiteralPath (Join-Path $r 'entity-map.json')) | Should -Be 'edited in the work path'
        Test-Path -LiteralPath (Join-Path $r 'new.json') | Should -BeFalse
        Should -Invoke Write-Info -Times 1 -Exactly -ParameterFilter { $m -like 'Seeded the working resources*' }
    }

    It 'warns, without changing anything, when a working template differs from or is missing against the repo' {
        $r = Initialize-DmfWorkResources -WorkPath $wp -SourcePath $src
        Initialize-DmfWorkResources -WorkPath $wp -SourcePath $src | Out-Null
        Should -Invoke Write-Warn -Times 0 -Exactly

        Set-Content -LiteralPath (Join-Path $src '010 - Test Setup\Manifest.xml') -Value '<DataManagementPackageManifest a="1" />'
        New-Item -ItemType Directory -Path (Join-Path $src '020 - New') -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $src '020 - New\Manifest.xml') -Value '<DataManagementPackageManifest />'
        Set-Content -LiteralPath (Join-Path $src 'entity-map.json') -Value 'v2'
        New-Item -ItemType Directory -Path (Join-Path $r 'Captured only') -Force | Out-Null

        $d = @(Get-DmfWorkResourcesDrift -WorkResources $r -SourcePath $src)
        ($d | ForEach-Object { "$($_.Template)=$($_.Change)" }) -join ',' | Should -Be '010 - Test Setup=differs,020 - New=missing'

        Initialize-DmfWorkResources -WorkPath $wp -SourcePath $src | Out-Null
        Should -Invoke Write-Warn -Times 1 -Exactly -ParameterFilter { $m -like '2 template(s)*010 - Test Setup (differs)*020 - New (missing)*' }
        (Get-Content -LiteralPath (Join-Path $r '010 - Test Setup\Manifest.xml')) | Should -Be '<DataManagementPackageManifest />'
    }

    It 'seeds an existing but empty resources folder' {
        New-Item -ItemType Directory -Path (Join-Path $wp 'resources') -Force | Out-Null
        $r = Initialize-DmfWorkResources -WorkPath $wp -SourcePath $src
        Test-Path -LiteralPath (Join-Path $r '010 - Test Setup\Manifest.xml') | Should -BeTrue
    }

    It 'creates a work path that does not exist yet' {
        $deep = Join-Path $wp 'not\yet'
        $r = Initialize-DmfWorkResources -WorkPath $deep -SourcePath $src
        Test-Path -LiteralPath (Join-Path $r 'entity-map.json') | Should -BeTrue
    }

    It 'copies nothing under -WhatIf and returns the source to read' {
        $r = Initialize-DmfWorkResources -WorkPath $wp -SourcePath $src -WhatIf
        $r | Should -Be $src
        Test-Path -LiteralPath (Join-Path $wp 'resources') | Should -BeFalse
        Should -Invoke Write-Info -Times 1 -Exactly -ParameterFilter { $m -like '*would be seeded*' }
    }

    It 'warns and returns the working folder when the source is missing' {
        $r = Initialize-DmfWorkResources -WorkPath $wp -SourcePath (Join-Path $wp 'no-such-folder')
        $r | Should -Be (Join-Path $wp 'resources')
        Test-Path -LiteralPath $r | Should -BeFalse
        Should -Invoke Write-Warn -Times 1 -Exactly
    }
}

# =============================================================================
#  The three offline runs together: defaults land under the work path, and
#  nothing is written in $env:TEMP, the current directory or the repo.
# =============================================================================
Describe 'Work path end to end (offline)' {
    BeforeAll {
        $root = New-TestFolder 'guard'
        $wp   = Join-Path $root 'work'
        $tmp  = Join-Path $root 'temp'
        $cwd  = Join-Path $root 'cwd'
        New-Item -ItemType Directory -Path $tmp, $cwd -Force | Out-Null

        # What the repo looks like before: top-level entries, and resources\.
        function Get-RepoState {
            $res = @(Get-ChildItem -LiteralPath (Join-Path $repoRoot 'resources') -Recurse -File -Force)
            [pscustomobject]@{
                Top       = (@(Get-ChildItem -LiteralPath $repoRoot -Force | ForEach-Object Name | Sort-Object) -join '|')
                Resources = $res.Count
                Newest    = $(if ($res.Count) { ($res | Measure-Object -Property LastWriteTimeUtc -Maximum).Maximum } else { $null })
            }
        }
        $repoBefore = Get-RepoState

        # The package ConvertFrom-DmfPackage.ps1 finds by default: where
        # Invoke-ProjectExport.ps1 -WorkPath would have downloaded it.
        [void](New-TestPackage -Root (Join-Path $wp 'downloads\contoso-uat') -Name '010-Test-Setup-USMF_20261201100000' `
            -DefinitionGroupName '010 - Test Setup USMF' -Entities @(
                @{ Name = 'Currencies'; Rows = @(, @('CURRENCYCODE', 'NAME')) + @(, @('EUR', 'Euro')) + @(, @('USD', 'US Dollar')) }
            ))

        $savedTemp = $env:TEMP; $savedTmp = $env:TMP
        $env:TEMP = $tmp; $env:TMP = $tmp
        Push-Location -LiteralPath $cwd
        try {
            $compareOut  = Invoke-TestScript 'Compare-EnvironmentData.ps1' @{ Folder1 = $fixtureA; Folder2 = $fixtureB; WorkPath = $wp }
            $convertOut  = Invoke-TestScript 'ConvertFrom-DmfPackage.ps1' @{ WorkPath = $wp; EnvironmentName = 'contoso-uat'; LegalEntityId = 'USMF' }
            $convertExit = $LASTEXITCODE
            $exportOut   = Invoke-TestScript 'Invoke-ProjectExport.ps1' @{
                EnvironmentUrl = $envUrl; TenantId = $tenant; LegalEntityId = 'USMF'
                TemplateName = '010 - System Setup'; WhatIf = $true; WorkPath = $wp
            }
        } finally {
            Pop-Location
            $env:TEMP = $savedTemp; $env:TMP = $savedTmp
        }
    }

    It 'Compare-EnvironmentData.ps1 writes the HTML under reports\ and the log under logs\' {
        @(Get-TestFiles (Join-Path $wp 'reports') | Where-Object { $_ -like 'DMFDataDiff_*.html' }).Count | Should -Be 1
        @(Get-TestFiles (Join-Path $wp 'logs') | Where-Object { $_ -like 'DMFDataDiff_*.log' }).Count | Should -Be 1
        $compareOut | Should -Contain "    Work path  : $wp"
    }

    It 'ConvertFrom-DmfPackage.ps1 reads downloads\ENV, writes snapshots\ENV\LE and seeds resources\' {
        $convertExit | Should -Be 0
        $out = Join-Path $wp 'snapshots\contoso-uat\USMF'
        Test-Path -LiteralPath (Join-Path $out '_pull.json') | Should -BeTrue
        Test-Path -LiteralPath (Join-Path $out 'Currencies.json') | Should -BeTrue
        $convertOut | Should -Contain "    Packages   : $(Join-Path $wp 'downloads\contoso-uat')"
        $top = @(Get-ChildItem -LiteralPath (Join-Path $repoRoot 'resources') -Force | ForEach-Object Name | Sort-Object) -join '|'
        @(Get-ChildItem -LiteralPath (Join-Path $wp 'resources') -Force | ForEach-Object Name | Sort-Object) -join '|' | Should -Be $top
        @($convertOut | Where-Object { $_ -like '*Seeded the working resources*' }).Count | Should -Be 1
    }

    It 'Invoke-ProjectExport.ps1 -WhatIf prints a download folder under downloads\contoso and logs under logs\' {
        $exportOut | Should -Contain "    Download to  : $(Join-Path $wp 'downloads\contoso')"
        $exportOut | Should -Contain "    Templates    : Local  ($(Join-Path $wp 'resources'))"
        @(Get-TestFiles (Join-Path $wp 'logs') | Where-Object { $_ -like 'DMFProjectExport_*.log' }).Count | Should -Be 1
        Test-Path -LiteralPath (Join-Path $wp 'downloads\contoso') | Should -BeFalse   # -WhatIf: only announced
    }

    It 'writes nothing in $env:TEMP, the current directory or the repo' {
        Get-TestFiles $tmp | Should -BeNullOrEmpty
        Get-TestFiles $cwd | Should -BeNullOrEmpty
        @(Get-ChildItem -LiteralPath $root -Force | ForEach-Object Name | Sort-Object) -join ',' | Should -Be 'cwd,temp,work'
        $after = Get-RepoState
        $after.Top       | Should -Be $repoBefore.Top
        $after.Resources | Should -Be $repoBefore.Resources
        $after.Newest    | Should -Be $repoBefore.Newest
    }
}

# =============================================================================
#  Per script: defaults under the work path, and explicit parameters win
# =============================================================================
Describe 'Compare-EnvironmentData.ps1 -WorkPath' {
    AfterEach { Remove-Item Env:DMF_WORKPATH -ErrorAction SilentlyContinue }

    It 'lets an explicit -HtmlPath and -LogPath win' {
        $wp   = Join-Path (New-TestFolder 'cmp') 'work'
        $html = Join-Path (New-TestFolder 'cmp-out') 'diff.html'
        [void](Invoke-TestScript 'Compare-EnvironmentData.ps1' @{ Folder1 = $fixtureA; Folder2 = $fixtureB; WorkPath = $wp; HtmlPath = $html; LogPath = '' })
        Test-Path -LiteralPath $html | Should -BeTrue
        Test-Path -LiteralPath $wp | Should -BeFalse
    }

    It 'creates the folder of an explicit -HtmlPath, -JsonPath or change-list -HtmlPath that does not exist yet' {
        $out = Join-Path (New-TestFolder 'cmp-new') 'not\there\yet'
        [void](Invoke-TestScript 'Compare-EnvironmentData.ps1' @{ Folder1 = $fixtureA; Folder2 = $fixtureB; HtmlPath = (Join-Path $out 'a.html'); JsonPath = (Join-Path $out 'd.json'); LogPath = '' })
        [void](Invoke-TestScript 'Compare-EnvironmentData.ps1' @{ Folder1 = $fixtureA; Folder2 = $fixtureB; ReportStyle = 'ChangeList'; HtmlPath = (Join-Path $out 'c.html'); LogPath = '' })
        foreach ($f in 'a.html', 'd.json', 'c.html') { Test-Path -LiteralPath (Join-Path $out $f) | Should -BeTrue -Because $f }
    }

    It 'reads the shorthand form from snapshots\' {
        $wp = Join-Path (New-TestFolder 'cmp') 'work'
        foreach ($e in 'env-a', 'env-b') {
            New-Item -ItemType Directory -Path (Join-Path $wp "snapshots\$e") -Force | Out-Null
            Copy-Item -LiteralPath (Join-Path $fixtureData "$e\USMF") -Destination (Join-Path $wp "snapshots\$e") -Recurse
        }
        $out = Invoke-TestScript 'Compare-EnvironmentData.ps1' @{ Reference = 'env-a/USMF'; Difference = 'env-b/USMF'; WorkPath = $wp; HtmlPath = ''; LogPath = '' }
        $out | Should -Contain "    Reference  : $(Join-Path $wp 'snapshots\env-a\USMF')"
    }

    It 'lets an explicit -DataPath win' {
        $wp  = Join-Path (New-TestFolder 'cmp') 'work'
        $out = Invoke-TestScript 'Compare-EnvironmentData.ps1' @{ Reference = 'env-a/USMF'; Difference = 'env-b/USMF'; DataPath = $fixtureData; WorkPath = $wp; HtmlPath = ''; LogPath = '' }
        $out | Should -Contain "    Reference  : $fixtureA"
    }

    It 'takes the work path from DMF_WORKPATH' {
        $wp = Join-Path (New-TestFolder 'cmp') 'work'
        $env:DMF_WORKPATH = $wp
        [void](Invoke-TestScript 'Compare-EnvironmentData.ps1' @{ Folder1 = $fixtureA; Folder2 = $fixtureB; LogPath = '' })
        @(Get-TestFiles (Join-Path $wp 'reports') | Where-Object { $_ -like 'DMFDataDiff_*.html' }).Count | Should -Be 1
    }

    It 'names the change list as before, under reports\, and reads resources\ of the work path' {
        Mock Initialize-DmfWorkResources { $r = Join-Path $WorkPath 'resources'; New-Item -ItemType Directory -Path $r -Force | Out-Null; $r }
        $wp = Join-Path (New-TestFolder 'cmp') 'work'
        $cl = Join-Path $repoRoot 'tests\fixtures\changelist'
        [void](Invoke-TestScript 'Compare-EnvironmentData.ps1' @{ Folder1 = (Join-Path $cl 'ref\USMF'); Folder2 = (Join-Path $cl 'diff\USMF'); ReportStyle = 'ChangeList'; WorkPath = $wp; LogPath = '' })
        Should -Invoke Initialize-DmfWorkResources -Times 1 -Exactly -ParameterFilter { $WorkPath -eq $wp }
        @(Get-TestFiles (Join-Path $wp 'reports') | Where-Object { $_ -like 'DMFChangeList_*.html' }).Count | Should -Be 1
    }

    It 'lets an explicit change-list -ResourcesPath win' {
        Mock Initialize-DmfWorkResources { throw 'must not be called' }
        $wp = Join-Path (New-TestFolder 'cmp') 'work'
        $cl = Join-Path $repoRoot 'tests\fixtures\changelist'
        [void](Invoke-TestScript 'Compare-EnvironmentData.ps1' @{ Folder1 = (Join-Path $cl 'ref\USMF'); Folder2 = (Join-Path $cl 'diff\USMF'); ReportStyle = 'ChangeList'; ResourcesPath = (Join-Path $cl 'resources'); WorkPath = $wp; HtmlPath = ''; LogPath = '' })
        Should -Invoke Initialize-DmfWorkResources -Times 0 -Exactly
    }
}

Describe 'ConvertFrom-DmfPackage.ps1 -WorkPath' {
    BeforeAll {
        $pkgRoot = New-TestFolder 'cv-pkg'
        $entities = @(@{ Name = 'Currencies'; Rows = @(, @('CURRENCYCODE', 'NAME')) + @(, @('EUR', 'Euro')) })
        [void](New-TestPackage -Root $pkgRoot -Name '010-Test-Setup-USMF_20261201100000' -DefinitionGroupName '010 - Test Setup USMF' -Entities $entities)
        $res = New-TestFolder 'cv-res'

        # The packages where Invoke-ProjectExport.ps1 -WorkPath downloads them.
        function Copy-TestPackages {
            param([string]$WorkPath)
            $dl = Join-Path $WorkPath 'downloads\contoso-uat'
            New-Item -ItemType Directory -Path $dl -Force | Out-Null
            Get-ChildItem -LiteralPath $pkgRoot | Copy-Item -Destination $dl -Recurse
        }
    }

    It 'lets explicit -PackagePath, -OutPath and -ResourcesPath win' {
        $wp  = Join-Path (New-TestFolder 'cv') 'work'
        $out = Join-Path (New-TestFolder 'cv-out') 'USMF'
        [void](Invoke-TestScript 'ConvertFrom-DmfPackage.ps1' @{ PackagePath = $pkgRoot; OutPath = $out; ResourcesPath = $res; LegalEntityId = 'USMF'; WorkPath = $wp })
        $LASTEXITCODE | Should -Be 0
        Test-Path -LiteralPath (Join-Path $out '_pull.json') | Should -BeTrue
        Test-Path -LiteralPath $wp | Should -BeFalse
    }

    It 'defaults only the path that is not given' {
        $wp = Join-Path (New-TestFolder 'cv') 'work'
        [void](New-TestWorkResources -WorkPath $wp)
        Copy-TestPackages -WorkPath $wp
        $out = Join-Path (New-TestFolder 'cv-out') 'USMF'
        $lines = Invoke-TestScript 'ConvertFrom-DmfPackage.ps1' @{ OutPath = $out; WorkPath = $wp; EnvironmentName = 'contoso-uat'; LegalEntityId = 'USMF' }
        $LASTEXITCODE | Should -Be 0
        $lines | Should -Contain "    Packages   : $(Join-Path $wp 'downloads\contoso-uat')"
        $lines | Should -Contain "    Resources  : $(Join-Path $wp 'resources')"
        Test-Path -LiteralPath (Join-Path $out '_pull.json') | Should -BeTrue
        Test-Path -LiteralPath (Join-Path $wp 'snapshots') | Should -BeFalse
    }

    It 'still requires -PackagePath and -OutPath without a work path' {
        { & (Join-Path $repoRoot 'ConvertFrom-DmfPackage.ps1') -LegalEntityId USMF 6>$null } | Should -Throw '*-PackagePath and -OutPath are required*'
        { & (Join-Path $repoRoot 'ConvertFrom-DmfPackage.ps1') -PackagePath $pkgRoot 6>$null } | Should -Throw '*-OutPath is required*'
    }

    It 'requires -EnvironmentName and -LegalEntityId when a path comes from the work path' {
        $wp = Join-Path (New-TestFolder 'cv') 'work'
        { & (Join-Path $repoRoot 'ConvertFrom-DmfPackage.ps1') -WorkPath $wp 6>$null } | Should -Throw '*-EnvironmentName and -LegalEntityId are required*'
        { & (Join-Path $repoRoot 'ConvertFrom-DmfPackage.ps1') -WorkPath $wp -EnvironmentName contoso-uat 6>$null } | Should -Throw '*-LegalEntityId is required*'
        Test-Path -LiteralPath $wp | Should -BeFalse
    }

    It 'copies no resources under -WhatIf' {
        $wp = Join-Path (New-TestFolder 'cv') 'work'
        Copy-TestPackages -WorkPath $wp
        $lines = Invoke-TestScript 'ConvertFrom-DmfPackage.ps1' @{ WorkPath = $wp; EnvironmentName = 'contoso-uat'; LegalEntityId = 'USMF'; WhatIf = $true }
        @($lines | Where-Object { $_ -like '*would be seeded*' }).Count | Should -Be 1
        Test-Path -LiteralPath (Join-Path $wp 'resources') | Should -BeFalse
        Test-Path -LiteralPath (Join-Path $wp 'snapshots') | Should -BeFalse
    }
}

Describe 'Invoke-ProjectExport.ps1 -WorkPath' {
    BeforeAll {
        $base = @{ EnvironmentUrl = $envUrl; TenantId = $tenant; LegalEntityId = 'USMF'; WhatIf = $true; LogPath = '' }
    }

    It 'lets an explicit -DownloadPath, -LogPath and -ResourcesPath win' {
        $wp = Join-Path (New-TestFolder 'pe') 'work'
        $dl = Join-Path (New-TestFolder 'pe-dl') 'dl'
        $out = Invoke-TestScript 'Invoke-ProjectExport.ps1' ($base + @{ TemplateName = 'minimal-utf8'; ResourcesPath = $manifests; DownloadPath = $dl; WorkPath = $wp })
        $out | Should -Contain "    Download to  : $dl"
        $out | Should -Contain "    Templates    : Local  ($manifests)"
        Test-Path -LiteralPath $wp | Should -BeFalse
    }

    It 'still disables the download with an explicit -DownloadPath ''''' {
        $wp  = Join-Path (New-TestFolder 'pe') 'work'
        $out = Invoke-TestScript 'Invoke-ProjectExport.ps1' ($base + @{ TemplateName = 'minimal-utf8'; ResourcesPath = $manifests; DownloadPath = ''; WorkPath = $wp })
        $out | Should -Contain '    Download     : disabled'
    }

    It 'reads templates from resources\ of the work path' {
        $wp  = Join-Path (New-TestFolder 'pe') 'work'
        $res = New-TestWorkResources -WorkPath $wp
        Copy-Item -LiteralPath (Join-Path $manifests 'minimal-utf8') -Destination $res -Recurse
        $out = Invoke-TestScript 'Invoke-ProjectExport.ps1' ($base + @{ TemplateName = 'minimal-utf8'; WorkPath = $wp })
        $out | Should -Contain "    Templates    : Local  ($res)"
        $out | Should -Contain "    Download to  : $(Join-Path $wp 'downloads\contoso')"
    }

    It 'puts the OData data folder under snapshots\' {
        $wp  = Join-Path (New-TestFolder 'pe') 'work'
        # The repo's own templates, read only: the OData filter hides the fixture manifest.
        $out = Invoke-TestScript 'Invoke-ProjectExport.ps1' ($base + @{ TemplateName = '010 - System Setup (OData)'; ResourcesPath = (Join-Path $repoRoot 'resources'); Mode = 'OData'; WorkPath = $wp })
        $out | Should -Contain "    Data path    : $(Join-Path $wp 'snapshots')"
        $out | Should -Contain "    Data folder  : $(Join-Path $wp 'snapshots\contoso\USMF')"
    }
}

Describe 'Invoke-TemplateExport.ps1 -WorkPath' {
    BeforeAll {
        $base = @{ EnvironmentUrl = $envUrl; TenantId = $tenant; LegalEntityId = 'USMF'; TemplateName = 'T1'; WhatIf = $true }
    }

    It 'downloads under downloads\ENVIRONMENT and logs under logs\' {
        $wp  = Join-Path (New-TestFolder 'te') 'work'
        $out = Invoke-TestScript 'Invoke-TemplateExport.ps1' ($base + @{ WorkPath = $wp })
        $out | Should -Contain "    Download to  : $(Join-Path $wp 'downloads\contoso')"
        @(Get-TestFiles (Join-Path $wp 'logs') | Where-Object { $_ -like 'DMFExport_*.log' }).Count | Should -Be 1
    }

    It 'lets an explicit -DownloadPath and -LogPath win' {
        $wp  = Join-Path (New-TestFolder 'te') 'work'
        $dl  = New-TestFolder 'te-dl'
        $out = Invoke-TestScript 'Invoke-TemplateExport.ps1' ($base + @{ WorkPath = $wp; DownloadPath = $dl; LogPath = '' })
        $out | Should -Contain "    Download to  : $dl"
        Test-Path -LiteralPath $wp | Should -BeFalse
    }
}

Describe 'Export-TemplateDefinition.ps1 -WorkPath' {
    It 'captures into resources\ of the work path' {
        $wp  = Join-Path (New-TestFolder 'td') 'work'
        $res = New-TestWorkResources -WorkPath $wp
        $out = Invoke-TestScript 'Export-TemplateDefinition.ps1' @{ EnvironmentUrl = $envUrl; TenantId = $tenant; TemplateName = 'T1'; WhatIf = $true; WorkPath = $wp }
        $out | Should -Contain "    Resources    : $res"
    }

    It 'seeds entity-map.json in the work path and logs under logs\ (seed-only run, no sign-in)' {
        Mock Connect-DmfEnvironment { throw 'offline test: no sign-in' }
        $wp  = Join-Path (New-TestFolder 'td') 'work'
        $res = New-TestWorkResources -WorkPath $wp
        $out = Invoke-TestScript 'Export-TemplateDefinition.ps1' @{ EnvironmentUrl = $envUrl; TenantId = $tenant; SeedFromPath = $manifests; WorkPath = $wp }
        $out | Should -Contain "    Entity map   : $(Join-Path $res 'entity-map.json')  (0 entries)"
        @(Get-TestFiles (Join-Path $wp 'logs') | Where-Object { $_ -like 'DMFTemplateCapture_*.log' }).Count | Should -Be 1
    }

    It 'lets an explicit -ResourcesPath win' {
        $wp  = Join-Path (New-TestFolder 'td') 'work'
        $res = New-TestFolder 'td-res'
        $out = Invoke-TestScript 'Export-TemplateDefinition.ps1' @{ EnvironmentUrl = $envUrl; TenantId = $tenant; TemplateName = 'T1'; WhatIf = $true; WorkPath = $wp; ResourcesPath = $res }
        $out | Should -Contain "    Resources    : $res"
        Test-Path -LiteralPath $wp | Should -BeFalse
    }
}

# Sign-in is mocked to fail: these scripts have no -WhatIf (or reach sign-in
# first), so the run stops right after the header, which is what is checked.
Describe 'Scripts that sign in: Get-ExecutionJobReport.ps1, Invoke-PackageUpload.ps1' {
    BeforeEach {
        Mock Connect-DmfEnvironment { throw 'offline test: no sign-in' }
        Mock Start-Transcript {}
        Mock Stop-Transcript {}
        Mock Write-Host {}
        Mock Write-Info {}
        Mock Write-Step {}
    }

    It 'Get-ExecutionJobReport.ps1 puts the HTML under reports\ and the log under logs\' {
        $wp = Join-Path (New-TestFolder 'jr') 'work'
        { & (Join-Path $repoRoot 'Get-ExecutionJobReport.ps1') -EnvironmentUrl $envUrl -TenantId $tenant -WorkPath $wp } | Should -Throw '*offline test*'
        Should -Invoke Start-Transcript -Times 1 -Exactly -ParameterFilter { $Path -like (Join-Path $wp 'logs\DMFJobReport_*.log') }
        Should -Invoke Write-Info -Times 1 -Exactly -ParameterFilter { $m -like "HTML report  : $(Join-Path $wp 'reports\DMFJobReport_')*.html" }
        Should -Invoke Write-Info -Times 1 -Exactly -ParameterFilter { $m -eq "Work path    : $wp" }
    }

    It 'Get-ExecutionJobReport.ps1 lets an explicit -HtmlPath and -LogPath win' {
        $wp   = Join-Path (New-TestFolder 'jr') 'work'
        $html = Join-Path (New-TestFolder 'jr-out') 'report.html'
        { & (Join-Path $repoRoot 'Get-ExecutionJobReport.ps1') -EnvironmentUrl $envUrl -TenantId $tenant -WorkPath $wp -HtmlPath $html -LogPath '' } | Should -Throw '*offline test*'
        Should -Invoke Start-Transcript -Times 0 -Exactly
        Should -Invoke Write-Info -Times 1 -Exactly -ParameterFilter { $m -eq "HTML report  : $html" }
        Test-Path -LiteralPath $wp | Should -BeFalse
    }

    It 'Invoke-PackageUpload.ps1 logs under logs\ instead of next to the uploads' {
        $wp = Join-Path (New-TestFolder 'pu') 'work'
        $up = New-TestFolder 'pu-up'
        { & (Join-Path $repoRoot 'Invoke-PackageUpload.ps1') -EnvironmentUrl $envUrl -TenantId $tenant -LegalEntityId USMF -UploadPath $up -WorkPath $wp } | Should -Throw '*No .zip files*'
        Should -Invoke Start-Transcript -Times 1 -Exactly -ParameterFilter { $Path -like (Join-Path $wp 'logs\DMFUpload_*.log') }
        Get-TestFiles $up | Should -BeNullOrEmpty
    }

    It 'Invoke-PackageUpload.ps1 lets an explicit -LogPath win' {
        $wp  = Join-Path (New-TestFolder 'pu') 'work'
        $up  = New-TestFolder 'pu-up'
        $log = Join-Path $up 'mine.log'
        { & (Join-Path $repoRoot 'Invoke-PackageUpload.ps1') -EnvironmentUrl $envUrl -TenantId $tenant -LegalEntityId USMF -UploadPath $up -WorkPath $wp -LogPath $log } | Should -Throw '*No .zip files*'
        Should -Invoke Start-Transcript -Times 1 -Exactly -ParameterFilter { $Path -eq $log }
    }
}

Describe 'Invoke-BaselineImport.ps1 -WorkPath' {
    BeforeEach {
        Mock Start-Transcript {}
        Mock Stop-Transcript {}
        Mock Write-Host {}
        Mock Write-Info {}
        Mock Write-Step {}
        Mock Write-Warn {}
        $packages = New-TestFolder 'bi-packages'   # empty: the run stops after the header
        $base = @{ EnvironmentUrl = $envUrl; TenantId = $tenant; LegalEntityId = 'USMF'; ResourcesPath = $packages; WhatIf = $true }
    }

    It 'builds the zips in temp\ and logs under logs\' {
        $wp   = Join-Path (New-TestFolder 'bi') 'work'
        $p    = $base + @{ WorkPath = $wp }
        { & (Join-Path $repoRoot 'Invoke-BaselineImport.ps1') @p } | Should -Throw '*No subfolders*'
        Should -Invoke Write-Info -Times 1 -Exactly -ParameterFilter { $m -eq "Output       : $(Join-Path $wp 'temp')" }
        Should -Invoke Start-Transcript -Times 1 -Exactly -ParameterFilter { $Path -like (Join-Path $wp 'logs\DMFImport_*.log') }
        Test-Path -LiteralPath (Join-Path $wp 'temp') | Should -BeFalse   # -WhatIf: only announced
    }

    It 'lets an explicit -OutputPath and -LogPath win' {
        $wp   = Join-Path (New-TestFolder 'bi') 'work'
        $zips = New-TestFolder 'bi-zips'
        $p    = $base + @{ WorkPath = $wp; OutputPath = $zips; LogPath = '' }
        { & (Join-Path $repoRoot 'Invoke-BaselineImport.ps1') @p } | Should -Throw '*No subfolders*'
        Should -Invoke Write-Info -Times 1 -Exactly -ParameterFilter { $m -eq "Output       : $zips" }
        Should -Invoke Start-Transcript -Times 0 -Exactly
    }
}

Describe 'Invoke-EnvironmentProbe.ps1 -WorkPath' {
    BeforeAll {
        $base = @{ EnvironmentUrl = $envUrl; TenantId = $tenant; LegalEntityId = 'USMF'; WhatIf = $true }
    }

    It 'writes results under reports\ and the log under logs\' {
        $wp  = Join-Path (New-TestFolder 'pr') 'work'
        $out = Invoke-TestScript 'Invoke-EnvironmentProbe.ps1' ($base + @{ WorkPath = $wp })
        $out | Should -Contain "    Output       : $(Join-Path $wp 'reports')"
        @($out | Where-Object { $_ -like "    Log          : $(Join-Path $wp 'logs\EnvironmentProbes_contoso_')*.log" }).Count | Should -Be 1
    }

    It 'lets an explicit -OutputPath '''' (console only) and -LogPath win' {
        $wp  = Join-Path (New-TestFolder 'pr') 'work'
        $log = Join-Path (New-TestFolder 'pr-log') 'probe.log'
        $out = Invoke-TestScript 'Invoke-EnvironmentProbe.ps1' ($base + @{ WorkPath = $wp; OutputPath = ''; LogPath = $log })
        $out | Should -Contain '    Output       : (console only)'
        $out | Should -Contain "    Log          : $log"
        Test-Path -LiteralPath $wp | Should -BeFalse
    }
}

Describe 'New-ODataTemplates.ps1 -WorkPath' {
    BeforeEach {
        Mock Start-Transcript {}
        Mock Stop-Transcript {}
        Mock Write-Host {}
        Mock Write-Info {}
        Mock Write-Warn {}
    }

    It 'generates into resources\ of the work path and logs under logs\' {
        $wp  = Join-Path (New-TestFolder 'od') 'work'
        $res = New-TestWorkResources -WorkPath $wp   # no catalog: the run stops after the header
        { & (Join-Path $repoRoot 'New-ODataTemplates.ps1') -WorkPath $wp -WhatIf } | Should -Throw "*'$(Join-Path $res 'entity-catalog.json')'*"
        Should -Invoke Start-Transcript -Times 1 -Exactly -ParameterFilter { $Path -like (Join-Path $wp 'logs\DMFODataTemplates_*.log') }
    }

    It 'lets an explicit -ResourcesPath and -LogPath win' {
        $wp  = Join-Path (New-TestFolder 'od') 'work'
        $res = New-TestFolder 'od-res'
        { & (Join-Path $repoRoot 'New-ODataTemplates.ps1') -WorkPath $wp -ResourcesPath $res -LogPath '' -WhatIf } | Should -Throw "*'$(Join-Path $res 'entity-catalog.json')'*"
        Should -Invoke Start-Transcript -Times 0 -Exactly
        Test-Path -LiteralPath $wp | Should -BeFalse
    }
}

Describe 'Expand-ExportedPackages.ps1 -WorkPath' {
    It 'shows the work path and writes nothing there' {
        Mock Write-Host {}
        Mock Write-Info {}
        Mock Write-Step {}
        $wp  = Join-Path (New-TestFolder 'ex') 'work'
        $src = New-TestFolder 'ex-src'
        { & (Join-Path $repoRoot 'Expand-ExportedPackages.ps1') -SourcePath $src -WorkPath $wp } | Should -Throw '*No .zip files*'
        Should -Invoke Write-Info -Times 1 -Exactly -ParameterFilter { $m -eq "Work path    : $wp" }
        Test-Path -LiteralPath $wp | Should -BeFalse
    }
}

Describe 'Invoke-AcceptanceTest.ps1 work path' {
    AfterEach { Remove-Item Env:DMF_WORKPATH -ErrorAction SilentlyContinue }

    It 'falls back to DMF_WORKPATH' {
        $wp = Join-Path (New-TestFolder 'at') 'work'
        $env:DMF_WORKPATH = $wp
        $out = Invoke-TestScript 'Invoke-AcceptanceTest.ps1' @{ Offline = $true; WhatIf = $true }
        $out | Should -Contain "    Work path   : $wp"
        Test-Path -LiteralPath $wp | Should -BeFalse   # -WhatIf creates nothing
    }

    It 'prefers -WorkPath to DMF_WORKPATH' {
        $env:DMF_WORKPATH = Join-Path $TestDrive 'from-env'
        $wp  = Join-Path (New-TestFolder 'at') 'work'
        $out = Invoke-TestScript 'Invoke-AcceptanceTest.ps1' @{ Offline = $true; WhatIf = $true; WorkPath = $wp }
        $out | Should -Contain "    Work path   : $wp"
    }

    It 'keeps its $env:TEMP default when neither is set' {
        $out = Invoke-TestScript 'Invoke-AcceptanceTest.ps1' @{ Offline = $true; WhatIf = $true }
        @($out | Where-Object { $_ -like "    Work path   : $(Join-Path $env:TEMP 'DmfAcceptance_')*" }).Count | Should -Be 1
    }
}
