# EnvironmentDataLoader

PowerShell toolset for importing and migrating data in **Dynamics 365 Finance & Operations** via the Data Management Framework (DMF) API.

---

## Contents

- [Requirements](#requirements)
- [Repository structure](#repository-structure)
- [Authentication](#authentication)
- [Working directory](#working-directory)
- [Scripts](#scripts)
  - [Invoke-BaselineImport.ps1](#invoke-baselineimportps1)
  - [Invoke-TemplateExport.ps1](#invoke-templateexportps1)
  - [Invoke-ProjectExport.ps1](#invoke-projectexportps1)
  - [Expand-ExportedPackages.ps1](#expand-exportedpackagesps1)
  - [Invoke-PackageUpload.ps1](#invoke-packageuploadps1)
  - [Get-ExecutionJobReport.ps1](#get-executionjobreportps1)
  - [Export-TemplateDefinition.ps1](#export-templatedefinitionps1)
  - [New-ODataTemplates.ps1](#new-odatatemplatesps1)
  - [Compare-EnvironmentData.ps1](#compare-environmentdataps1)
  - [ConvertFrom-DmfPackage.ps1](#convertfrom-dmfpackageps1)
  - [Invoke-EnvironmentProbe.ps1](#invoke-environmentprobeps1)
- [Templates](#templates)
- [OData snapshots](#odata-snapshots)
- [Use cases](#use-cases)
- [Full migration pipeline](#full-migration-pipeline)
- [Entity execution ordering](#entity-execution-ordering)
- [Library modules](#library-modules)
- [Tests](#tests)

---

## Requirements

- PowerShell 5.1 or later
- Network access to the D365 F&O environment and Azure Blob Storage
- A Microsoft Entra (Azure AD) account with permissions to sign in to D365
- The **Data Management** workspace must be accessible in the target environment

---

## Repository structure

```
EnvironmentDataLoader/
├── Invoke-BaselineImport.ps1     Import local packages (xlsx + Manifest) into D365
├── Invoke-TemplateExport.ps1     Export templates to local .zip files (uses template directly)
├── Invoke-ProjectExport.ps1      Build a DMF project from template lines, then export
├── Expand-ExportedPackages.ps1   Extract downloaded .zip files into review folders
├── Invoke-PackageUpload.ps1      Upload pre-built .zip files into D365
├── Get-ExecutionJobReport.ps1    Report on execution job results; surface errors for correction
├── Export-TemplateDefinition.ps1 Capture D365 templates (incl. Microsoft defaults) into resources/<Name>/Manifest.xml
├── New-ODataTemplates.ps1        Generate `<template> (OData)` variants holding only OData-reachable entities
├── ConvertFrom-DmfPackage.ps1    Turn expanded DMF export packages into snapshot folders the compare reads
├── Compare-EnvironmentData.ps1   Diff two snapshot folders; analysis or change-list HTML report + findings on the pipeline
├── Invoke-EnvironmentProbe.ps1   Verify the Metadata-service / OData behaviours the OData path relies on
├── docs/fdd/                     Functional design documents
├── docs/use-cases/               Guides: setup between two productions; open orders into UAT; package and legal entity compare
├── docs/custom-packages.md       How to author a template / package by hand and mark it custom
├── tests/                        Pester tests for lib/ (Invoke-Pester ./tests)
├── data/                         OData snapshots: data/<env>/<legal entity>/<Entity>.json  (git-ignored)
├── resources/
│   ├── entity-map.json           Entity resolution cache: DMF label -> AOT name -> OData collection, keys
│   ├── entity-catalog.json       Shipped catalog of every data entity: label, AOT name, OData flag, keys
│   ├── entity-alternates.json    Reviewed substitutes for non-OData entities, with the evidence for each
│   ├── 900 - Open transactions/  Hand-authored template, marked custom in template.json (use case 2)
│   └── 010 - System Setup/       A template (Manifest.xml) that is also a package (xlsx present)
│       ├── Manifest.xml
│       ├── PackageHeader.xml
│       └── *.xlsx
└── lib/
    ├── DmfAuth.ps1               Device-code sign-in, silent token refresh
    ├── DmfOData.ps1              OData URL building, escaping, paging
    ├── DmfTemplate.ps1           Manifest.xml read / validate / build / write; template folders
    ├── DmfMetadata.ps1           Entity resolution via entity-map.json + F&O Metadata service
    ├── DmfEntityCatalog.ps1      Reads resources/entity-catalog.json and resolves labels against it
    ├── DmfPull.ps1               OData snapshot files and the _pull.json run index
    ├── DmfPackageSnapshot.ps1    DMF package folders -> snapshot files (ConvertFrom-DmfPackage.ps1)
    ├── DmfXlsx.ps1               Minimal .xlsx reader (no Excel, no ImportExcel)
    ├── DmfChangeList.ps1         Change-list report for Compare-EnvironmentData.ps1 -ReportStyle ChangeList
    ├── DmfProject.ps1            Export project lifecycle: name, pre-creation delete, post-export removal
    ├── DmfCompare.ps1            Snapshot comparison engine
    ├── DmfHtml.ps1               Shared HTML report styling
    ├── DmfOutput.ps1             Console output and transcript helpers
    ├── DmfWorkPath.ps1           -WorkPath / DMF_WORKPATH: one folder for everything a run writes
    ├── DmfRequest.ps1            REST client with automatic retry
    ├── DmfPackage.ps1            Package discovery and entity ordering
    └── DmfZip.ps1                DMF zip inspection helpers
```

---

## Authentication

All scripts that connect to D365 sign in through Microsoft Entra.  Every script accepts `-AuthMode`:

| Mode | What happens |
|---|---|
| `Auto` (default) | On an interactive desktop the **default browser opens** on the Entra sign-in page — usually already signed in, so you just pick the account — and the script continues as soon as Entra redirects back to a listener on `http://localhost:<random port>`.  If that does not complete within three minutes, or no browser can be opened, the script falls back to the device code. |
| `Browser` | Browser only; fails instead of falling back. |
| `DeviceCode` | Prints a short code and URL to enter in any browser (RFC 8628).  Use it over SSH, in containers, or on servers without a browser: |

```
To sign in, use a web browser to open the page https://microsoft.com/devicelogin
and enter the code XXXXXXXXX to authenticate.
```

The browser flow is the standard authorization-code flow with PKCE, using the same public Azure CLI client (it permits localhost redirects), so no app registration is required.  The listener is a plain loopback socket, so it needs no administrator rights, and it only ever accepts the one redirect.  The sign-in line in the console reports who signed in and by which mode.  The token is obtained once per run and reused for all API calls in that session.

Sign-in also requests `offline_access`.  When the tenant grants it, the sign-in line reads *Silent refresh enabled* and the scripts renew the access token automatically ten minutes before it expires — on every request, including retries after a long throttling wait — so whole-environment sweeps that run longer than the token lifetime (typically 60–90 minutes) no longer fail with HTTP 401.  Should a 401 still arrive, the request renews the token and retries once before giving up.  If the tenant does not issue a refresh token the sign-in line says so and the scripts warn as expiry approaches, exactly as before.

Entra does not let a script ask for a longer access token; the refresh token is the supported mechanism, and by default it lives for days with a sliding window, subject to your tenant's Conditional Access sign-in-frequency policies.  For fully unattended runs (schedulers, CI) a service principal with client-credentials sign-in would remove the interactive step entirely; that needs an app registration and a matching entry under *System administration → Setup → Microsoft Entra ID applications* in D365, and is not implemented yet.  Tokens are held in memory only and are never written to logs or files.

**Client ID used:** `1950a258-227b-4e31-a9cf-717495945fc2` (the public Azure CLI application — no app registration required).

---

## Working directory

Left to their defaults, the scripts write to four places: `$env:TEMP` (compare and job reports, probe results, logs, import zips), the current directory (`Invoke-ProjectExport.ps1` downloads and its log), the repo's `data/` (OData snapshots) and the repo's `resources/` (`entity-map.json` updates, captured and generated templates).  A run that misses one parameter leaves business data in `%TEMP%` or inside the repo.

Every script therefore takes `-WorkPath <folder>`.  When it is given, or the environment variable `DMF_WORKPATH` is set (the parameter wins), every file a run writes by default goes under that one folder:

```
<WorkPath>/
├── downloads/<environment>/   DMF export packages, one folder per environment (first label of the host name)
├── snapshots/<env>/<LE>/      OData pulls and converted DMF packages
├── reports/                   HTML and JSON reports, probe results
├── logs/                      transcripts, with the same file names as before
├── resources/                 working copy of the repo's resources/, seeded on first use
└── temp/                      import zips built by Invoke-BaselineImport.ps1
```

| Script | Defaults that move under the work path |
|---|---|
| `Invoke-ProjectExport.ps1` | `-DownloadPath` to `downloads\<environment>`, `-DataPath` to `snapshots`, `-ResourcesPath` to `resources`, log to `logs` |
| `Invoke-TemplateExport.ps1` | `-DownloadPath` to `downloads\<environment>`, log to `logs` |
| `ConvertFrom-DmfPackage.ps1` | `-PackagePath` to `downloads\<EnvironmentName>`, `-OutPath` to `snapshots\<EnvironmentName>\<LegalEntityId>`, `-ResourcesPath` to `resources` |
| `Compare-EnvironmentData.ps1` | `-HtmlPath` to `reports`, log to `logs`, shorthand `-DataPath` to `snapshots`, change-list `-ResourcesPath` to `resources` |
| `Export-TemplateDefinition.ps1` | `-ResourcesPath` to `resources`, log to `logs` |
| `New-ODataTemplates.ps1` | `-ResourcesPath` to `resources`, log to `logs` |
| `Get-ExecutionJobReport.ps1` | `-HtmlPath` to `reports`, log to `logs` |
| `Invoke-EnvironmentProbe.ps1` | `-OutputPath` to `reports`, log to `logs` |
| `Invoke-BaselineImport.ps1` | `-OutputPath` (temporary zips) to `temp`, log to `logs`.  `-ResourcesPath` is input and keeps its default |
| `Invoke-PackageUpload.ps1` | log to `logs` instead of next to the uploads |
| `Expand-ExportedPackages.ps1` | nothing: it writes only under `-DestinationPath` and keeps no log.  The work path is shown in the header |
| `Invoke-AcceptanceTest.ps1` | already had `-WorkPath`; it now also falls back to `DMF_WORKPATH`, and keeps its own layout |

Rules:

- **A parameter you pass always wins.**  `''` still means suppress: `-HtmlPath ''`, `-LogPath ''`, `-DownloadPath ''` and `-OutputPath ''` behave exactly as before.
- **Without a work path nothing changes.**  Every script keeps the defaults in its parameter table.
- A relative work path is resolved against the current directory.  Folders are created when they are needed; `-WhatIf` only announces download and output folders, as before.
- **`resources\` is seeded once.**  The first run that needs it copies the repo's `resources/` into `<WorkPath>\resources` and says so on the console.  After that the copy is used as it is and never overwritten or topped up, so `entity-map.json` updates, captured templates and generated OData templates stay in the work path.  To pick up later changes from the repo, copy them in by hand or start a new work path.  Under `-WhatIf` nothing is copied and the preview reads the repo's `resources/`.
- `ConvertFrom-DmfPackage.ps1` needs `-PackagePath` and `-OutPath` without a work path, as before.  With one, both become optional, but then `-EnvironmentName` and `-LegalEntityId` are required: they name the folders.
- Each script prints the work path in its header, next to the other settings.

```powershell
# One folder for a whole comparison: export both environments the DMF way, convert, compare
$env:DMF_WORKPATH = 'C:\DMF\run1'
foreach ($url in 'https://contoso.operations.dynamics.com', 'https://contoso-uat.sandbox.operations.dynamics.com') {
    .\Invoke-ProjectExport.ps1 -EnvironmentUrl $url -TenantId 'contoso.onmicrosoft.com' -LegalEntityId USMF -TemplateName '010 - System Setup' -Force
}
.\ConvertFrom-DmfPackage.ps1 -EnvironmentName contoso     -LegalEntityId USMF
.\ConvertFrom-DmfPackage.ps1 -EnvironmentName contoso-uat -LegalEntityId USMF
.\Compare-EnvironmentData.ps1 -Reference 'contoso/USMF' -Difference 'contoso-uat/USMF'   # report in C:\DMF\run1\reports
```

---

## Scripts

### Invoke-BaselineImport.ps1

Discovers package folders under a local directory, builds a DMF zip from each one, uploads it to Azure Blob Storage, and imports it into D365 via `ImportFromPackage`.

Each package folder must contain:
- `Manifest.xml` — entity definitions and file mappings
- One or more `.xlsx` files — one per entity
- *(optional)* `ordering.json` — per-package entity execution overrides

The manifest is rebuilt before upload with optimised `ExecutionUnit / LevelInExecutionUnit / SequenceInLevel` values so that independent entity chains can run in parallel inside D365 DMF.

#### Parameters

| Parameter | Required | Default | Description |
|---|---|---|---|
| `-EnvironmentUrl` | Yes | — | D365 base URL, e.g. `https://contoso.operations.dynamics.com` |
| `-TenantId` | Yes | — | Entra tenant ID or domain, e.g. `contoso.onmicrosoft.com` |
| `-LegalEntityId` | Yes | — | D365 company to import into, e.g. `DAT` |
| `-PackageName` | No | — | Import exactly this folder without showing the menu |
| `-ResourcesPath` | No | `./resources` | Root directory containing package subfolders |
| `-OutputPath` | No | `$env:TEMP` | Directory for the temporary zip files; `<WorkPath>\temp` with a work path |
| `-AuthMode` | No | `Auto` | `Auto` opens the browser on an interactive desktop and falls back to the device code; `Browser`; `DeviceCode` (SSH, servers without a browser) |
| `-LogPath` | No | auto | Transcript log path (`DMFImport_<timestamp>.log` in `-OutputPath`, or `<WorkPath>\logs`); pass `''` to suppress |
| `-WorkPath` | No | `$env:DMF_WORKPATH` | [Working directory](#working-directory): the zips go to `temp\` and the log to `logs\` under it.  `-ResourcesPath` is unaffected |
| `-PollIntervalSeconds` | No | `30` | Status check interval (5–300) |
| `-TimeoutMinutes` | No | `60` | Per-package polling timeout (1–480) |
| `-MaxRetries` | No | `3` | Retry limit for transient REST failures (0–10) |
| `-Force` | No | off | Skip the confirmation prompt |
| `-WhatIf` | No | off | Validate without making any API calls |
| `-NoOverwrite` | No | off | Preserve existing D365 records |
| `-KeepZip` | No | off | Keep the generated zip after upload |
| `-PassThru` | No | off | Emit result objects: `Package, Status, ExecutionId, Elapsed` |

#### Examples

```powershell
# Interactive: discover all packages and select which to import
.\Invoke-BaselineImport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'DAT'
```

```powershell
# Non-interactive: import one package, skip confirmation, write a log
.\Invoke-BaselineImport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'DAT' `
    -PackageName    '010 - System Setup' `
    -Force `
    -LogPath        'C:\Logs\import.log'
```

```powershell
# Dry-run: validate all packages without touching D365
.\Invoke-BaselineImport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'DAT' `
    -WhatIf
```

```powershell
# Import from a custom directory into a non-default company
.\Invoke-BaselineImport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'USMF' `
    -ResourcesPath  'C:\DMF\Packages' `
    -NoOverwrite
```

---

### Invoke-TemplateExport.ps1

Reads the list of DMF definition-group templates from a D365 environment, lets you select which ones to export, submits `ExportToPackage` jobs, polls for completion, and downloads the resulting zip files.

> **Prerequisite — a data project must already exist for each template.**
> `ExportToPackage` resolves `definitionGroupId` against **data projects** (`DataManagementDefinitionGroups`), not templates (`DefinitionGroupTemplateHeaders`).  This script passes the template ID straight through, so it only succeeds for templates that have an identically-named data project in the environment.  Templates without one fail with:
>
> ```
> HTTP 400: Data project <TemplateId> does not exist.
> ```
>
> The failure is per-template — the run continues and reports the rest — but on a stock environment most templates will fail this way.  **To export templates that have no matching data project, use [`Invoke-ProjectExport.ps1`](#invoke-projectexportps1)**, which builds the project from the template lines first.  List the names this script can accept with `GET /data/DataManagementDefinitionGroups`.
>
> `-TemplateName` also accepts a **data project name** directly, so an existing project can be re-exported without recreating it.  `Invoke-ProjectExport.ps1` deletes the `"<template> <company>"` project it creates once the export is done; run it with `-KeepProject` to leave that project in place for a later re-export here.

#### Parameters

| Parameter | Required | Default | Description |
|---|---|---|---|
| `-EnvironmentUrl` | Yes | — | D365 base URL |
| `-TenantId` | Yes | — | Entra tenant ID or domain |
| `-LegalEntityId` | Yes | — | D365 company to export from |
| `-TemplateName` | No | — | Export exactly this template (DefinitionGroupId) without showing the menu |
| `-DownloadPath` | No | `$env:TEMP` | Directory to save downloaded zip files (`<WorkPath>\downloads\<environment>` with a work path); pass `''` to get the URL only |
| `-AuthMode` | No | `Auto` | `Auto` opens the browser on an interactive desktop and falls back to the device code; `Browser`; `DeviceCode` (SSH, servers without a browser) |
| `-LogPath` | No | auto | Transcript log path (`DMFExport_<timestamp>.log` in `-DownloadPath`, `$env:TEMP` when that is `''`, or `<WorkPath>\logs`); pass `''` to suppress |
| `-WorkPath` | No | `$env:DMF_WORKPATH` | [Working directory](#working-directory): downloads go to `downloads\<environment>\` and the log to `logs\` under it |
| `-PollIntervalSeconds` | No | `30` | Status check interval (5–300) |
| `-TimeoutMinutes` | No | `60` | Per-template polling timeout (1–480) |
| `-MaxRetries` | No | `3` | Retry limit for transient REST failures (0–10) |
| `-Force` | No | off | Skip the confirmation prompt |
| `-WhatIf` | No | off | With `-TemplateName`: no API calls at all. Without: fetches the template list (read-only) for the menu, then exits without exporting |
| `-PassThru` | No | off | Emit result objects: `Template, TemplateId, Status, ExecutionId, DownloadUrl, DownloadedTo, Elapsed` |

#### Examples

```powershell
# Interactive: list all templates in the environment and choose which to export
.\Invoke-TemplateExport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'DAT'
```

```powershell
# Export a specific template and download the zip to C:\DMF\Downloads
.\Invoke-TemplateExport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'DAT' `
    -TemplateName   'SystemSetupExport' `
    -DownloadPath   'C:\DMF\Downloads' `
    -Force
```

```powershell
# Export several templates and capture results for further processing.
# Note: -Force skips only the "Proceed?" confirmation -- the selection menu is
# still shown.  Enter A at the prompt to pick every template.
# For an unattended all-templates sweep use Invoke-ProjectExport.ps1 -All -Force.
$exports = .\Invoke-TemplateExport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'DAT' `
    -DownloadPath   'C:\DMF\Downloads' `
    -Force `
    -PassThru

$exports | Where-Object Status -eq 'Succeeded' | Select-Object TemplateId, DownloadedTo
```

```powershell
# WhatIf with a named template — zero API calls, no authentication needed
.\Invoke-TemplateExport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'DAT' `
    -TemplateName   'SystemSetupExport' `
    -WhatIf
```

---

### Invoke-ProjectExport.ps1

Builds a dedicated DMF export project from a template's entity lines, then exports and downloads it.  Unlike `Invoke-TemplateExport.ps1` — which runs `ExportToPackage` directly against the template — this script first creates a named DMF project (`DataManagementDefinitionGroups`) populated with one entity record per template line, then exports that project.

Templates come from **local folders by default** (`-TemplateSource Local`, see [Templates](#templates)) or from the environment (`-TemplateSource Environment`).  With `-Mode OData` the same entities are read straight from the OData endpoints into JSON instead of running a DMF export job — see [OData snapshots](#odata-snapshots).

The template list is filtered to the ones that suit the mode: `-Mode Dmf` hides the generated `(OData)` companions, and `-Mode OData` hides the source templates those companions replace along with any template that has nothing readable over OData.  See [OData variants](#odata-variants); `-TemplateName` bypasses the filter.

Because it creates the data project itself, this script works for **every** template — including the ones `Invoke-TemplateExport.ps1` cannot export because no matching data project exists.  It is the right choice for exporting a whole environment, or when `Invoke-TemplateExport.ps1` fails with *"Data project ... does not exist."*  Add `-KeepProject` when you need a persistent, inspectable DMF project in D365 that matches the template structure.

Note that it **writes to the source environment** while it runs: one data project is created per template, and any existing project with the same name is deleted first.  Once the template's export is over, the project it created is **deleted again**, whether the export succeeded, failed, was canceled or timed out, so an `-All` sweep of a configuration ("golden") environment does not leave one project per template behind in every copy made from it.  Only projects the run created are deleted.  A delete that fails is a warning, not a failure of the template; the end of the run lists each project that could not be removed, with the reason, so it can be deleted by hand.  `-KeepProject` keeps the projects instead, for example to re-export one later with `Invoke-TemplateExport.ps1 -TemplateName "<template> <company>"`.  Templates that have no lines are reported as `Skipped` rather than exported.

Two things stay behind that the API cannot remove:

- **Staging rows.**  Entities are added with `SkipStaging=Yes`; an entity that does not support it falls back to `SkipStaging=No`, and its export writes rows to the DMF staging tables.
- **Job history.**  Every export job stays in **Data management > Job history**.  Clear it with the Data management job history cleanup feature.

**Per-template flow:**
1. Fetch all lines from `DefinitionGroupTemplateLines` for the selected template.
2. Delete any existing DMF project named `"<TemplateId> <LegalEntityId>"` (404 is silently ignored).  Characters D365 refuses in a project name (`( ) & . / :` and the like) become spaces and the name is cut to 60 characters, so `Leave and absence (Multiple leave types per plan - Off)` exports as project `Leave and absence Multiple leave types per plan - Off USMF`.
3. Create a fresh export project with that name.
4. `POST` one entity record to `DataManagementDefinitionGroupDetails` per template line.
5. Submit `ExportToPackage`, poll for completion, download the zip and **extract it** into `<DownloadPath>\<TemplateId>-<LegalEntity>_<timestamp>\` (the zip is deleted after extraction).  The folder is a ready package: `Manifest.xml`, `PackageHeader.xml` and one xlsx per entity, importable by `Invoke-BaselineImport.ps1` and usable as a template.
6. Delete the project created in step 3 (`DELETE /data/DataManagementDefinitionGroups('<name>')`): after the download, or after the URL is retrieved when `-DownloadPath ''`, and also after a failed, canceled or timed-out export once its execution ID has been logged.  Skipped with `-KeepProject`.  The summary shows `removed`, `kept` or `NOT REMOVED` per template.

#### Parameters

| Parameter | Required | Default | Description |
|---|---|---|---|
| `-EnvironmentUrl` | Yes | — | D365 base URL |
| `-TenantId` | Yes | — | Entra tenant ID or domain |
| `-LegalEntityId` | No | prompted | D365 company to export from; prompted interactively if omitted |
| `-TemplateName` | No | — | Process these templates (TemplateIds, one or more) without showing the menu; one sign-in serves them all |
| `-All` | No | off | Process every validated template without showing the menu; cannot be combined with `-TemplateName`. With `-Force` it also requires `-LegalEntityId` |
| `-TemplateSource` | No | `Local` | `Local` lists template folders under `-ResourcesPath`; `Environment` lists the environment's validated templates |
| `-ResourcesPath` | No | `./resources` | Root scanned for template folders; also holds `entity-map.json`.  `<WorkPath>\resources` with a work path |
| `-Mode` | No | `Dmf` | `Dmf` creates a DMF project and exports a package; `OData` reads the entities via OData into JSON |
| `-DataPath` | No | `./data` | OData mode: root for `<env>/<legal entity>/` snapshot folders.  `<WorkPath>\snapshots` with a work path |
| `-MaxRecordsPerEntity` | No | `0` | OData mode: per-entity safety cap (0 = unlimited); a capped entity is written truncated and reported as `Truncated` |
| `-RefreshEntityMap` | No | off | OData mode: ignore cached resolutions and re-query the Metadata service (manual entries are kept) |
| `-IncludeDisabled` | No | off | Include manifest lines marked `Disable=true` (local templates) |
| `-KeepProject` | No | off | Dmf mode: leave each data project in the source environment after its export instead of deleting it (needed to re-export it later with `Invoke-TemplateExport.ps1`) |
| `-DownloadPath` | No | current directory | Dmf mode: directory that receives one extracted package folder per template (created if missing); `<WorkPath>\downloads\<environment>` with a work path; pass `''` to get the URL only |
| `-AuthMode` | No | `Auto` | `Auto` opens the browser on an interactive desktop and falls back to the device code; `Browser`; `DeviceCode` (SSH, servers without a browser) |
| `-LogPath` | No | auto | Transcript log path (`DMFProjectExport_<timestamp>.log` in `-DownloadPath`, `$env:TEMP` when that is `''`, or `<WorkPath>\logs`); pass `''` to suppress |
| `-WorkPath` | No | `$env:DMF_WORKPATH` | [Working directory](#working-directory): downloads, snapshots, resources and the log default under it |
| `-PollIntervalSeconds` | No | `30` | Status check interval (5–300) |
| `-TimeoutMinutes` | No | `60` | Per-template polling timeout (1–480) |
| `-MaxRetries` | No | `3` | Retry limit for transient REST failures (0–10) |
| `-Force` | No | off | Skip the confirmation prompt |
| `-WhatIf` | No | off | With `-TemplateName`: no API calls at all. Without: fetches the template list (read-only) for the menu, then exits without creating or exporting. In Dmf mode it lists each project that would be created and, unless `-KeepProject`, removed after its export |
| `-PassThru` | No | off | Dmf mode, one object per template: `Template, TemplateId, ProjectName, LegalEntityId, Status, LinesAdded, ExecutionId, DownloadUrl, DownloadedTo, Elapsed, ProjectRemoved` (`$true` deleted after the export; `$false` the delete failed and the project is still there; `$null` kept with `-KeepProject` or never created). OData mode, one per entity: `Templates, Entity, TargetEntity, Collection, LegalEntityId, Status, Reason, RecordCount, File, Elapsed` |

With `-TemplateSource Local` and `-WhatIf` the script makes **no API calls at all** (the template list is local); with `-Mode OData -WhatIf` it additionally shows, per entity, how it would resolve from `entity-map.json` and which file would be written.

#### Examples

```powershell
# Pull every entity of a local template via OData into .\data\<env>\USMF\
.\Invoke-ProjectExport.ps1 `
    -EnvironmentUrl 'https://contoso-uat.sandbox.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'USMF' `
    -TemplateName   '010 - System Setup' `
    -Mode           OData
```

```powershell
# Whole environment via OData: the union of every local template, unattended
.\Invoke-ProjectExport.ps1 -EnvironmentUrl 'https://contoso.operations.dynamics.com' -TenantId 'contoso.onmicrosoft.com' `
    -LegalEntityId 'USMF' -All -Mode OData -Force -PassThru |
    Where-Object Status -ne 'Pulled' | Format-Table Entity, Status, Reason
```

```powershell
# Interactive: list templates, prompt for selection and legal entity
.\Invoke-ProjectExport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com'
```

```powershell
# Supply legal entity up front, select templates interactively
.\Invoke-ProjectExport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'USMF'
```

```powershell
# Non-interactive: one template, skip confirmation, download to C:\DMF\Downloads
.\Invoke-ProjectExport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'USMF' `
    -TemplateName   '010 - System Setup' `
    -DownloadPath   'C:\DMF\Downloads' `
    -Force
```

```powershell
# WhatIf with a named template — zero API calls
.\Invoke-ProjectExport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'USMF' `
    -TemplateName   '010 - System Setup' `
    -WhatIf
```

```powershell
# Export multiple templates and capture results
$results = .\Invoke-ProjectExport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'USMF' `
    -DownloadPath   'C:\DMF\Downloads' `
    -Force `
    -PassThru

$results | Select-Object ProjectName, LinesAdded, Status, DownloadedTo
```

```powershell
# Every template in the environment, fully unattended (no selection menu)
$results = .\Invoke-ProjectExport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'USMF' `
    -DownloadPath   'C:\DMF\Downloads' `
    -PollIntervalSeconds 10 `
    -All `
    -Force `
    -PassThru

# Anything that did not succeed can be re-run individually with -TemplateName
$results | Where-Object Status -notin 'Succeeded', 'Skipped' |
    Format-Table TemplateId, Status, ExecutionId

# Projects that could not be removed (also listed at the end of the run)
$results | Where-Object ProjectRemoved -eq $false | Format-Table ProjectName, Status
```

```powershell
# Keep the project so Invoke-TemplateExport.ps1 can re-export it later
.\Invoke-ProjectExport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'USMF' `
    -TemplateName   '010 - System Setup' `
    -KeepProject

.\Invoke-TemplateExport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'USMF' `
    -TemplateName   '010 - System Setup USMF'
```

```powershell
# Preview an all-templates sweep -- read-only, nothing created or exported
.\Invoke-ProjectExport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'USMF' `
    -All `
    -WhatIf
```

---

### Expand-ExportedPackages.ps1

Extracts downloaded DMF package zip files into individual subfolders.  Each subfolder becomes a self-contained package directory (Manifest.xml + xlsx files) that `Invoke-BaselineImport.ps1` can import directly.

This is the **review step** in the migration pipeline: after extraction you can open, edit, or filter the xlsx files before re-importing into a target environment.

No D365 API calls are made — this script is entirely local.

#### Parameters

| Parameter | Required | Default | Description |
|---|---|---|---|
| `-SourcePath` | Yes | — | Directory containing downloaded `.zip` files |
| `-DestinationPath` | No | `SourcePath` | Root directory where per-package subfolders are created |
| `-PackageName` | No | — | Extract exactly this zip (with or without `.zip` extension) without showing the menu |
| `-WorkPath` | No | `$env:DMF_WORKPATH` | Accepted for consistency and shown in the header; moves nothing, since this script writes only under `-DestinationPath` and keeps no log |
| `-Force` | No | off | Delete and re-extract if the destination folder already exists |
| `-WhatIf` | No | off | Show what would be extracted without writing any files |
| `-PassThru` | No | off | Emit result objects: `Package, DefinitionGroupId, ExtractedTo, XlsxCount, EntityCount, Status` |

Destination subfolders are named after the zip filename (without extension), preserving the timestamp so multiple exports of the same template do not collide.  Existing folders are shown in the menu in cyan; they are skipped unless `-Force` is specified.

#### Examples

```powershell
# Interactive: list all zips in the download folder and choose which to extract
.\Expand-ExportedPackages.ps1 `
    -SourcePath      'C:\DMF\Downloads' `
    -DestinationPath 'C:\DMF\Packages'
```

```powershell
# Extract everything, overwriting any folders that already exist
.\Expand-ExportedPackages.ps1 `
    -SourcePath      'C:\DMF\Downloads' `
    -DestinationPath 'C:\DMF\Packages' `
    -Force
```

```powershell
# Extract a single zip
.\Expand-ExportedPackages.ps1 `
    -SourcePath      'C:\DMF\Downloads' `
    -DestinationPath 'C:\DMF\Packages' `
    -PackageName     'SystemSetupExport_20240101120000'
```

```powershell
# WhatIf: preview extraction targets without writing anything
.\Expand-ExportedPackages.ps1 `
    -SourcePath 'C:\DMF\Downloads' `
    -WhatIf
```

---

### Invoke-PackageUpload.ps1

Uploads pre-built DMF package zip files directly to D365 without rebuilding the manifest.  Use this when you have complete, ready-to-import zips — for example, packages downloaded directly from another environment or obtained from a third party.

The definition group ID used in the `ImportFromPackage` call is read from `Manifest.xml` inside each zip, so the package is imported exactly as assembled.

#### Parameters

| Parameter | Required | Default | Description |
|---|---|---|---|
| `-EnvironmentUrl` | Yes | — | D365 base URL |
| `-TenantId` | Yes | — | Entra tenant ID or domain |
| `-LegalEntityId` | Yes | — | D365 company to import into |
| `-UploadPath` | Yes | — | Directory containing the `.zip` files to upload |
| `-PackageName` | No | — | Upload exactly this zip (with or without `.zip` extension) without showing the menu |
| `-AuthMode` | No | `Auto` | `Auto` opens the browser on an interactive desktop and falls back to the device code; `Browser`; `DeviceCode` (SSH, servers without a browser) |
| `-LogPath` | No | auto | Transcript log path (`DMFUpload_<timestamp>.log` in `-UploadPath`, or `<WorkPath>\logs`); pass `''` to suppress |
| `-WorkPath` | No | `$env:DMF_WORKPATH` | [Working directory](#working-directory): the log goes to `logs\` under it instead of next to the uploads |
| `-PollIntervalSeconds` | No | `30` | Status check interval (5–300) |
| `-TimeoutMinutes` | No | `60` | Per-package polling timeout (1–480) |
| `-MaxRetries` | No | `3` | Retry limit for transient REST failures (0–10) |
| `-Force` | No | off | Skip the confirmation prompt |
| `-WhatIf` | No | off | Validate packages locally without making any API calls |
| `-NoOverwrite` | No | off | Preserve existing D365 records |
| `-PassThru` | No | off | Emit result objects: `Package, DefinitionGroupId, Status, ExecutionId, Elapsed` |

#### Examples

```powershell
# Interactive: list all zips in the folder and choose which to upload
.\Invoke-PackageUpload.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'DAT' `
    -UploadPath     'C:\DMF\Downloads'
```

```powershell
# Upload one specific package, skip confirmation, preserve existing records
.\Invoke-PackageUpload.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'USMF' `
    -UploadPath     'C:\DMF\Downloads' `
    -PackageName    'SystemSetupExport_20240101120000.zip' `
    -NoOverwrite `
    -Force
```

```powershell
# Dry-run: validate all zips in the directory without connecting to D365
.\Invoke-PackageUpload.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'DAT' `
    -UploadPath     'C:\DMF\Downloads' `
    -WhatIf
```

---

### Get-ExecutionJobReport.ps1

Queries the D365 OData API for all `DataManagementExecutionJobs` whose `Description` begins with `Copy legal entity` and produces a professional, self-contained HTML report of every per-entity `DataManagementExecutionJobDetails` record, as well as a colour-coded console summary.

The HTML report includes summary cards (jobs, entities, clean/warning/error counts, failed records), source and target legal entity parsed from each job description, and a single table with all entity rows grouped by job.  Designed to be run after an import — share the HTML file with the team, correct source data for flagged entities, and re-run as many times as needed.

**Row colour coding:**

| Colour | Meaning |
|---|---|
| Green | Both staging and target finished with no failed records — no action needed |
| Yellow | Non-error anomaly or failed-record count > 0 — review recommended |
| Red | Staging or target error / aborted — manual data correction required |

For any job that contains a red entity, the script additionally calls `GetExecutionSummaryStatus` from the D365 Data Management API to retrieve and display the platform-level execution result alongside the Execution ID for drill-down in **D365 > Data management > Job history**.

#### Parameters

| Parameter | Required | Default | Description |
|---|---|---|---|
| `-EnvironmentUrl` | Yes | — | D365 base URL, e.g. `https://contoso.operations.dynamics.com` |
| `-TenantId` | Yes | — | Entra tenant ID or domain, e.g. `contoso.onmicrosoft.com` |
| `-AuthMode` | No | `Auto` | `Auto` opens the browser on an interactive desktop and falls back to the device code; `Browser`; `DeviceCode` (SSH, servers without a browser) |
| `-LogPath` | No | auto | Transcript log path (`$env:TEMP`, or `<WorkPath>\logs`); pass `''` to suppress |
| `-HtmlPath` | No | auto | HTML report path (`$env:TEMP`, or `<WorkPath>\reports`); pass `''` to suppress HTML output |
| `-WorkPath` | No | `$env:DMF_WORKPATH` | [Working directory](#working-directory): the report goes to `reports\` and the log to `logs\` under it |
| `-MaxRetries` | No | `3` | Retry limit for transient REST failures (0–10) |
| `-IssuesOnly` | No | off | Show only rows that need attention in both the console table and the HTML report; clean rows are still counted in the summary cards |
| `-PassThru` | No | off | Emit enriched detail objects to the pipeline (see below) |

`-PassThru` objects include: `JobId`, `JobDescription`, `DefinitionGroupId`, `EntityName`, `StagingStatus`, `TargetStatus`, `StagingRecordsToBeProcessedCount`, `TargetRecordsCreatedCount`, `TargetRecordsUpdatedCount`, `FailedRecords`, `NeedsAttention`.

#### Examples

```powershell
# Full report for all three-digit-prefix jobs
.\Get-ExecutionJobReport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com'
```

```powershell
# Issues only -- save HTML to a specific path for sharing with the team
.\Get-ExecutionJobReport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -IssuesOnly `
    -HtmlPath       'C:\Reports\job_report.html'
```

```powershell
# Full report; explicit paths for both the HTML and the log
.\Get-ExecutionJobReport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -HtmlPath       'C:\Reports\job_report.html' `
    -LogPath        'C:\Reports\job_report.log'
```

```powershell
# Export all detail records to CSV for external tracking; suppress HTML
.\Get-ExecutionJobReport.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -HtmlPath       '' `
    -PassThru |
    Export-Csv -Path 'C:\Reports\job_report.csv' -NoTypeInformation
```

---

### Export-TemplateDefinition.ps1

Captures DMF templates from an environment into local template folders — `resources/<TemplateId>/Manifest.xml` plus `PackageHeader.xml` and a `template.json` sidecar with provenance (`"origin": "captured"`, source environment, capture time, per-line module / tags / category).  This is how Microsoft's default templates are brought into the repo: load them in D365 first (*Data management → Templates → Load default templates*), then run the script once with `-All`.

During capture every entity is resolved through `entity-map.json` and the F&O Metadata service, so each manifest line gets its `TargetEntity` (AOT name) and the map gains the OData collection, key fields and company-specific flag.  A captured template is therefore immediately usable with `Invoke-ProjectExport.ps1 -Mode OData`.  Unresolved labels are reported, not fatal.

`-SeedFromPath` harvests `EntityName → TargetEntity` pairs from any `Manifest.xml` already on disk (for example expanded exports) into the map without signing in; on its own it is a complete run.

#### Parameters

| Parameter | Required | Default | Description |
|---|---|---|---|
| `-EnvironmentUrl` | Yes | — | D365 base URL |
| `-TenantId` | Yes | — | Entra tenant ID or domain |
| `-TemplateName` | No | — | Capture exactly this template; skips the menu |
| `-All` | No | off | Capture every validated template; skips the menu |
| `-ResourcesPath` | No | `./resources` | Where `<TemplateId>/` folders and `entity-map.json` are written.  `<WorkPath>\resources` with a work path |
| `-SeedFromPath` | No | — | Folder(s) scanned recursively for `Manifest.xml` to seed the entity map; usable alone |
| `-Force` | No | off | Overwrite an existing folder's manifest, header and sidecar (`.xlsx` files are never touched).  A folder marked `"origin": "custom"` in `template.json` is never overwritten |
| `-NoResolve` | No | off | Skip Metadata-service resolution |
| `-NoSidecar` | No | off | Do not write `template.json` |
| `-Language` | No | `en-US` | Label language used for resolution |
| `-AuthMode` | No | `Auto` | `Auto` opens the browser on an interactive desktop and falls back to the device code; `Browser`; `DeviceCode` (SSH, servers without a browser) |
| `-LogPath` | No | auto | Transcript path (`$env:TEMP`, or `<WorkPath>\logs`); `''` suppresses |
| `-WorkPath` | No | `$env:DMF_WORKPATH` | [Working directory](#working-directory): captures and `entity-map.json` go to its `resources\`, the log to `logs\` |
| `-MaxRetries` | No | `3` | Retry limit for transient REST failures |
| `-WhatIf` | No | off | With `-TemplateName`: no API calls; otherwise the template list is fetched for the menu and nothing is written |
| `-PassThru` | No | off | One object per template: `TemplateId, Description, Lines, Resolved, Unresolved, Folder, Status, Elapsed` |

Statuses: `Captured`, `Skipped-Exists` (re-run with `-Force`), `Skipped-Custom` (the folder is a [custom template](#custom-templates)), `Skipped-NoLines`, `Failed`.

#### Examples

```powershell
# Capture every template after loading the Microsoft defaults in D365
.\Export-TemplateDefinition.ps1 -EnvironmentUrl 'https://contoso.operations.dynamics.com' -TenantId 'contoso.onmicrosoft.com' -All
```

```powershell
# Seed the entity map from expanded exports, no sign-in
.\Export-TemplateDefinition.ps1 -EnvironmentUrl 'https://contoso.operations.dynamics.com' -TenantId 'contoso.onmicrosoft.com' -SeedFromPath 'C:\DMF\Packages'
```

---

### New-ODataTemplates.ps1


Generates a `<template> (OData)` companion for each template, holding only the entities that can actually be read over OData, with `TargetEntity` filled in from [`entity-catalog.json`](#the-entity-catalog).  Entirely local -- no sign-in, and no development box.

Roughly a third of the entities in Microsoft's default templates are not OData-enabled, and the shortfall is very uneven — `500 - Retail`, `160 - Budgeting` and `150 - Fixed assets` are fully covered, while `022 - Workflow` has no OData-reachable entity at all.  Running `-Mode OData` against a stock template therefore reports a long list of `NotPublic` skips.  The generated companion contains only what works, so an OData run is clean and the DMF path is used knowingly for the rest.

```powershell
.\New-ODataTemplates.ps1 -WhatIf     # coverage report, writes nothing
.\New-ODataTemplates.ps1 -Force      # (re)generate them all
```

Per source line the script keeps the entity when it is OData-enabled, substitutes it when `entity-alternates.json` confirms a replacement, and otherwise drops it.  Every generated folder is marked `"origin": "custom"` so `Export-TemplateDefinition.ps1` never overwrites it, and its `template.json` records the evidence:

```json
"counts": { "source": 38, "kept": 37, "substituted": 2, "dropped": 1 },
"substituted": [ { "from": "Base job", "to": "Job base entity",
                   "targetEntity": "PayIntV1HcmJobBaseEntity",
                   "rootTable": "HcmJob", "fieldJaccard": 1.0 } ],
"dropped":     [ { "entity": "Union agreement duration",
                   "reason": "not OData-enabled (IsPublic=false, HcmUnionAgreementDurationEntity)" } ]
```

A template with no OData-capable entity generates nothing and is reported as `Skipped-NoCoverage`.

#### Parameters

| Parameter | Required | Default | Description |
|---|---|---|---|
| `-ResourcesPath` | No | `./resources` | Template folders plus the catalog and alternates files.  `<WorkPath>\resources` with a work path |
| `-CatalogPath` | No | `<ResourcesPath>\entity-catalog.json` | Explicit catalog path |
| `-AlternatesPath` | No | `<ResourcesPath>\entity-alternates.json` | Substitutions; without it none are made |
| `-TemplateName` | No | all | Generate for one source template |
| `-Suffix` | No | ` (OData)` | Folder-name suffix for the generated template |
| `-Force` | No | off | Overwrite an existing generated folder (otherwise `Skipped-Exists`) |
| `-LogPath` | No | auto | Transcript path (`$env:TEMP`, or `<WorkPath>\logs`); `''` suppresses |
| `-WorkPath` | No | `$env:DMF_WORKPATH` | [Working directory](#working-directory): generated folders go to its `resources\`, the log to `logs\` |
| `-WhatIf` | No | off | Coverage report only |
| `-PassThru` | No | off | One object per template: `Template, Lines, Kept, Substituted, Dropped, Coverage, Folder, Status` |

#### Why substitutions are rare

`entity-alternates.json` holds the reviewed replacements for entities that are not OData-enabled.  There are very few, and that is a property of the platform rather than a gap in the tooling: of the 568 non-OData entities across the shipped templates, **515 have no public entity reading their table at all**.  Of the 53 that do, most share the table but not the data — `Vendor charges group` and `Customer charge groups` both project `MarkupGroup` with identical fields and differ only in a query range (`Module=Vend` against `Module=Cust`).  A candidate is accepted only when the root table matches, the query ranges are **identical**, and the field overlap is at least 0.90 both ways.  Four survive.

Edit the file by hand to add or reject one; `status` must be `confirmed` for the generator to use it.

---

### Compare-EnvironmentData.ps1

Compares two snapshot folders produced by `Invoke-ProjectExport.ps1 -Mode OData`, or by `ConvertFrom-DmfPackage.ps1` from DMF exports, and reports entities present on one side only or pulled on neither, records added / removed / changed (by the entity's OData key stored in each file), the exact fields that moved, schema drift, and duplicate keys.  Entirely local — no sign-in.

Values are normalised before comparison unless `-Strict`: blanks equal null, `Yes`/`No` equal `true`/`false`, `1.50` equals `1.5`, ISO dates compare as instants, and the D365 "no date" sentinel (`1900-01-01`) equals null.  Ignored by default: `@odata.etag`, the `Created*` / `Modified*` audit fields, and `RecId` / `RecVersion`-style surrogates; `dataAreaId` **is** compared unless you add it to `-IgnoreFields` (useful when diffing two companies).  An ignored field is also dropped from the key.

Outputs a colour-coded console table, a **per-template (package) roll-up** built from what each side's `_pull.json` says pulled each entity, a self-contained HTML report (summary cards, package table, coverage, per-entity sections with a client-side filter box), an optional JSON delta, and with `-PassThru` one object per finding for `Export-Csv`.

The typical question is "how does package X's data differ between prod and UAT":

```powershell
# pull the same package from both environments into C:\DMF\<env>\USMF\ ...
.\Invoke-ProjectExport.ps1 -EnvironmentUrl 'https://contoso-prod.operations.dynamics.com' -TenantId 'contoso.onmicrosoft.com' -LegalEntityId 'USMF' -TemplateName '010 - System Setup' -Mode OData -DataPath 'C:\DMF' -Force
.\Invoke-ProjectExport.ps1 -EnvironmentUrl 'https://contoso-uat.sandbox.operations.dynamics.com' -TenantId 'contoso.onmicrosoft.com' -LegalEntityId 'USMF' -TemplateName '010 - System Setup' -Mode OData -DataPath 'C:\DMF' -Force

# ... then compare the two folders
.\Compare-EnvironmentData.ps1 -Folder1 'C:\DMF\contoso-prod\USMF' -Folder2 'C:\DMF\contoso-uat\USMF'
```

Folder 1 is the baseline (Reference); rows only in folder 2 are *Added*, rows only in folder 1 are *Removed*.  Pull several packages into the same folders over time and use `-Template` to look at one of them.  The full walkthrough — pulling both sides, reading each output, what to ignore, two companies, before/after snapshots, and the CI gate — is [use case 3](docs/use-cases/03-compare-a-package-between-environments.md).

#### Parameters

| Parameter | Required | Default | Description |
|---|---|---|---|
| `-ReferencePath` / `-DifferencePath` | one form | — | Full paths of the baseline and examined folders.  Aliases: `-Folder1` / `-Folder2`, `-Path1` / `-Path2`, `-Baseline` / `-Target` |
| `-Reference` / `-Difference` | one form | — | `<env>/<LE>` shorthand resolved under `-DataPath` |
| `-DataPath` | No | `./data` | Root for the shorthand form; `<WorkPath>\snapshots` with a work path |
| `-Entity` | No | all | Entity labels, wildcards allowed |
| `-Template` | No | all | Template (package) names, wildcards allowed; keeps the entities that either side's `_pull.json` attributes to them |
| `-IgnoreFields` | No | — | Field names or wildcards added to the defaults |
| `-NoDefaultIgnores` | No | off | Compare every field |
| `-KeyOverride` | No | — | `@{ 'Entity label' = 'Field1','Field2' }` to replace the stored key |
| `-Strict` | No | off | Raw text comparison, no normalisation |
| `-ChangesOnly` | No | off | Hide identical entities |
| `-MaxRowsPerEntity` | No | `500` | Cap on rows rendered per entity in the HTML |
| `-HtmlPath` | No | auto | HTML report path (`$env:TEMP`, or `<WorkPath>\reports`); `''` suppresses |
| `-JsonPath` | No | — | Write the machine-readable delta |
| `-LogPath` | No | auto | Transcript path (`$env:TEMP`, or `<WorkPath>\logs`); `''` suppresses |
| `-WorkPath` | No | `$env:DMF_WORKPATH` | [Working directory](#working-directory): the report, log, shorthand snapshots and change-list resources default under it |
| `-PassThru` | No | off | One object per finding: `Entity, ChangeType, Key, Field, ReferenceValue, DifferenceValue, Record` |
| `-FailOnDifference` | No | off | Exit code 2 when any difference exists (for CI) |
| `-ReportStyle` | No | `Analysis` | `Analysis`: the report described above, unchanged.  `ChangeList`: a work list for applying the differences by hand in the reference environment (see [Change-list report](#change-list-report)) |
| `-ListOnly` | No | none | ChangeList only.  Entity labels, wildcards allowed, whose records are listed per side and taken as a whole from folder 2, with no field-level differences.  Typically `-ListOnly 'Workflow*'` |
| `-DoNotApply` | No | see below | ChangeList only.  Entity labels, wildcards allowed, added to the default list of environment-specific entities shown under "Do not apply" |
| `-NoDefaultDoNotApply` | No | off | ChangeList only.  Use only the `-DoNotApply` patterns you give |
| `-MaskFields` | No | see below | ChangeList only.  Field names, wildcards allowed (case-insensitive), or `<entity>::<field>`, whose values show only their last 4 characters.  Added to the default list |
| `-NoDefaultMask` | No | off | ChangeList only.  Mask only the `-MaskFields` you give |
| `-ResourcesPath` | No | `./resources` | ChangeList only.  Folder of `<template>/template.json`, read for an entity's category when the snapshot doesn't record one.  `<WorkPath>\resources` with a work path |

`ChangeType` values: `Added`, `Removed`, `Changed`, `EntityOnlyInReference`, `EntityOnlyInDifference`, `EntityNotPulled`, `StaleFile`, `SchemaDrift`, `KeyCollision`.

- **`KeyCollision`**: records share a key.  They are all compared: equal ones are matched, and the others are *Added* or *Removed*, never *Changed*, because the key does not say which of them belong together.  Give a unique key with `-KeyOverride` to see field changes.
- **`not pulled on either side`**: neither side could pull the entity, so it was not compared.  Both reasons are shown.
- **`StaleFile`**: the entity's last pull failed on that side, and the file of an earlier pull was compared.

The last two are warnings, not differences, so `-FailOnDifference` ignores them.

#### Examples

```powershell
.\Compare-EnvironmentData.ps1 -Reference 'contoso-uat/USMF' -Difference 'contoso-prod/USMF'
```

```powershell
# Field-level changes for a few entities, to CSV
.\Compare-EnvironmentData.ps1 -Reference 'contoso-uat/USMF' -Difference 'contoso-prod/USMF' `
    -Entity 'Currencies', 'Number sequence*' -PassThru |
    Where-Object ChangeType -eq 'Changed' | Export-Csv delta.csv -NoTypeInformation
```

```powershell
# Two companies in one environment
.\Compare-EnvironmentData.ps1 -Reference 'contoso-uat/USMF' -Difference 'contoso-uat/DAT' -IgnoreFields dataAreaId
```


#### Change-list report

`-ReportStyle ChangeList` writes a different HTML page to `-HtmlPath`: a work list for a configuration compare, where people then apply the differences by hand.  **Folder 1 (Reference) is the environment to change; folder 2 (Difference) is the source of truth.**  So "Added" means present in folder 2 and missing from folder 1, and the action reads "Add to reference".  The console table, `-JsonPath` and `-PassThru` outputs are the same as for the analysis report.

```powershell
# Bring UAT's setup in line with prod: UAT is changed, prod is the truth
.\Compare-EnvironmentData.ps1 -Folder1 'C:\DMF\contoso-uat\USMF' -Folder2 'C:\DMF\contoso-prod\USMF' `
    -ReportStyle ChangeList -ListOnly 'Workflow*' -HtmlPath 'C:\DMF\uat-changelist.html'
```

The page has the same look, filter box and `-MaxRowsPerEntity` cap as the analysis report, and five sections:

| Section | What it holds |
|---|---|
| 1. Summary | Both folders (environment, legal entity, pull time, application version or "not recorded"); **schema drift first**, because drifted fields are not compared and not in the work list; counts per section; what the run could not see (entities on one side only or pulled on neither, and why, out-of-date files, keyless entities, key collisions, truncated pulls, templates pulled on one side only); Document and Transaction entities as counts only |
| 2. Apply | Configuration entities (category `Parameters` or `Reference`), grouped by template, then entity.  One row per difference: template, entity, record key, field, reference value, difference value, and the action: **Add to reference** (Added), **Remove from reference** (Removed) or **Change in reference** (Changed, one row per field) |
| 3. Review | Master data (category `Master`), and any entity whose category is unknown (labeled "Category unknown").  Counts per entity, rows in a collapsed block |
| 4. Listed, not compared | Entities matching `-ListOnly`: which records exist on each side (by key, or the first few fields when keyless), to be taken as a whole from folder 2.  No field-level differences |
| 5. Do not apply | Entities matching `-DoNotApply`: counts only, so nobody applies them |

An entity matching `-DoNotApply` goes there even if it also matches `-ListOnly`.  An entity on one side only is never in Apply; it is listed in the Summary with the reason from the other side's `_pull.json`.

**Category.** Taken from the snapshot's optional `entityCategory` envelope property (folder 2's file first; `ConvertFrom-DmfPackage.ps1` writes it, OData snapshots don't have it yet), then from an `entityCategory` on the entity's `_pull.json` entry, then from `resources/<template>/template.json` (`lines[].entityCategory`, matched by entity label) for each template the pull indexes list for the entity.  `Document` and `Transaction` are counted in the Summary; anything else not listed above goes to Review.

**Do not apply, default list.** `User information`, `Security user role association`, `System security user role organization`, `System security user role organization assignment`, `Retail trial user role association`, `Microsoft Entra ID Security groups`, `Azure active directory applications`, `Batch job`, `Batch jobs history`, `Batch server schedule`, `Server configuration`.  Add your own with `-DoNotApply`; replace the list with `-NoDefaultDoNotApply -DoNotApply ...`.

**Masking.** Values of masked fields show as four bullets and the last 4 characters (`••••3210`); values shorter than 5 characters are fully masked.  This applies everywhere on the page, the record key column included.  A pattern is a field name (wildcards, case-insensitive, so it also covers the upper-case DMF staging columns), or `<entity>::<field>` to mask a field only in matching entities.  Default list: `*BankAccountNumber`, `*RoutingNumber`, `*BankRegistrationNumber`, `*IBAN`, `*SWIFTCode`, `*BankContractAccount*` and `SWIFTNO` in every entity; `AccountNumber`, `ACCOUNTNUM`, `REGISTRATIONNUM` and `SWIFT` only in `*bank account*` entities, because elsewhere those names are customer, vendor or ledger account IDs, which are the keys a person needs to find the record.  Masking applies to the change-list HTML only: `-JsonPath`, `-PassThru` and the CSV you build from it still hold the full values, so treat those files accordingly.

```powershell
# Also mask a custom field; keep the defaults
.\Compare-EnvironmentData.ps1 -Folder1 ... -Folder2 ... -ReportStyle ChangeList -MaskFields 'TaxRegistrationNumber'

# Two companies in one environment, everything visible, no default do-not-apply list
.\Compare-EnvironmentData.ps1 -Reference 'contoso-uat/DAT' -Difference 'contoso-uat/USMF' -IgnoreFields dataAreaId `
    -ReportStyle ChangeList -NoDefaultMask -NoDefaultDoNotApply
```

---

### ConvertFrom-DmfPackage.ps1

Turns expanded DMF export packages into a snapshot folder in exactly the format the OData pull writes (`<Entity>.json` plus `_pull.json`), so `Compare-EnvironmentData.ps1` compares two DMF exports the same way it compares two OData pulls.  Entirely local: no sign-in, no API calls, and no Excel (the `.xlsx` files are read as zip archives of XML).

Use it for the entities OData cannot reach.  The OData pull only covers OData-enabled entities; many configuration entities (ledger parameters, print management, workflow setup and so on) are not.  `Invoke-ProjectExport.ps1 -Mode Dmf` exports every entity of a template and extracts each package to `<DownloadPath>\<template>-<LE>_<yyyyMMddHHmmss>\` (`Manifest.xml`, `PackageHeader.xml`, one `.xlsx` per entity).  This script reads those folders.

```powershell
# export the same templates from both environments (one download folder per environment) ...
.\Invoke-ProjectExport.ps1 -EnvironmentUrl 'https://contoso-prod.operations.dynamics.com' -TenantId 'contoso.onmicrosoft.com' -LegalEntityId 'USMF' -TemplateName '010 - System Setup' -Mode Dmf -DownloadPath 'C:\DMF\Downloads\contoso-prod'
.\Invoke-ProjectExport.ps1 -EnvironmentUrl 'https://contoso-uat.sandbox.operations.dynamics.com' -TenantId 'contoso.onmicrosoft.com' -LegalEntityId 'USMF' -TemplateName '010 - System Setup' -Mode Dmf -DownloadPath 'C:\DMF\Downloads\contoso-uat'

# ... convert each into a snapshot folder ...
.\ConvertFrom-DmfPackage.ps1 -PackagePath 'C:\DMF\Downloads\contoso-prod' -OutPath 'C:\DMF\snap\contoso-prod\USMF' -LegalEntityId USMF
.\ConvertFrom-DmfPackage.ps1 -PackagePath 'C:\DMF\Downloads\contoso-uat'  -OutPath 'C:\DMF\snap\contoso-uat\USMF'  -LegalEntityId USMF

# ... and compare them like any two pulls
.\Compare-EnvironmentData.ps1 -Folder1 'C:\DMF\snap\contoso-prod\USMF' -Folder2 'C:\DMF\snap\contoso-uat\USMF'
```

What it does with each package folder under `-PackagePath` (or with `-PackagePath` itself when it is one package):

- **Company.**  Read from the folder name (`...-USMF_20261201100000`).  A download folder often holds several companies' exports; pass `-LegalEntityId` and the others are skipped (reported as `OtherCompany`).  Without it, more than one company is an error.
- **Template.**  The manifest's `DefinitionGroupName` is the export project name, `<template> <LE>`; the company suffix is dropped.  If that does not name a folder under `-ResourcesPath`, the folder name's template part is matched against the template folders by the same name rule the export uses (`010 - System Setup` and `010-System-Setup`).  When one template was exported more than once, the newest package is used and the others are reported as `Superseded`.
- **Data.**  Each manifest line's `InputFilePath` (`<entity label>.xlsx`, characters that are invalid in file names removed) is read: row 1 is the column names, every later non-empty row a record, every value text.  Column names stay as DMF writes them (upper-case staging names such as `CURRENCYCODE`).  An entity listed in several templates is read from the newest package that has its file, and `_pull.json` lists every template.
- **Key.**  Key fields come from `resources/entity-map.json`, then `resources/entity-catalog.json`, and are matched to the column names without regard to case.  For a company-specific entity, a `dataAreaId` key that has no column is dropped (the folder holds one company).  If no key is known, or another key column is missing, the snapshot is written with an empty `keyFields` and compared **keyless**: only added and removed rows can be found, a changed row shows as one removed plus one added.  The run summary lists every keyless entity and why; use `-KeyOverride` on the compare to supply a key.
- **Category.**  `entityCategory` comes from the template's `template.json` (`lines[].entityCategory`), else from `entity-map.json`, and is omitted when neither knows it.
- **Missing data.**  An entity in a manifest whose data file is not in the package is recorded in `_pull.json` as `NoDataFile` with the reason, so the compare reports it as present on one side only, with that reason.  A line whose source format is not Excel is recorded as `Unsupported`; a file that cannot be read as `Failed`.

Console output follows the other scripts: a header, one line per entity (status, records, notes), the packages used or skipped, and a summary.  Exit code 1 when any entity failed.

#### Parameters

| Parameter | Required | Default | Description |
|---|---|---|---|
| `-PackagePath` | Yes, without a work path | `<WorkPath>\downloads\<EnvironmentName>` | A folder of expanded packages for one environment, or a single package folder |
| `-OutPath` | Yes, without a work path | `<WorkPath>\snapshots\<EnvironmentName>\<LegalEntityId>` | The snapshot folder to write (created when missing).  Use one per environment and company; an existing `_pull.json` there is merged, as the OData pull does |
| `-ResourcesPath` | No | `./resources` | Holds `entity-map.json`, `entity-catalog.json` and the template folders (`template.json`).  `<WorkPath>\resources` with a work path |
| `-LegalEntityId` | When the folder holds several companies, or `-PackagePath` / `-OutPath` come from the work path | from the folder names | Company to convert |
| `-EnvironmentName` | When `-PackagePath` / `-OutPath` come from the work path | name of `-PackagePath` (its parent for a single package) | Recorded in the snapshots and `_pull.json` |
| `-WorkPath` | No | `$env:DMF_WORKPATH` | [Working directory](#working-directory): makes `-PackagePath` and `-OutPath` optional (see above) |
| `-WhatIf` | No | off | Read the packages and report what would be written; writes nothing |
| `-PassThru` | No | off | One object per entity: `Package, Template, Entity, Status, RecordCount, KeyFields, Keyless, File, Reason` |

#### Examples

```powershell
# Preview one package
.\ConvertFrom-DmfPackage.ps1 -PackagePath 'C:\DMF\Downloads\contoso-uat\010-System-Setup-USMF_20261201100000' -OutPath 'C:\DMF\snap\contoso-uat\USMF' -WhatIf
```

```powershell
# Which entities will be compared keyless
.\ConvertFrom-DmfPackage.ps1 -PackagePath 'C:\DMF\Downloads\contoso-prod' -OutPath 'C:\DMF\snap\contoso-prod\DAT' -LegalEntityId DAT -PassThru |
    Where-Object Keyless | Select-Object Entity, Template, Reason
```

#### Limits

- Compare DMF snapshots with DMF snapshots.  Against an OData pull of the same entity, field names match without regard to case (`NAME` and `Name` are one field), but DMF and OData do not always expose the same fields, so expect some schema drift, and keys may differ (`-KeyOverride` helps).
- Values are compared as text after the usual normalization.  D365 writes every cell as text, so `.010000` and `0.01` compare equal.  A sheet edited and saved in Excel may hold dates as serial numbers (the number format is not read) and formulas as their cached result.
- Speed: roughly 35,000 cells a second on PowerShell 7 and several times that on Windows PowerShell 5.1 (a 20,000-row, 10-column sheet takes about 6 s and 1.5 s).
- An entity that was converted before and has no data file this time keeps its old `<Entity>.json` in `-OutPath`; the run warns about it.  Start from an empty folder for a clean snapshot.

---

### Invoke-EnvironmentProbe.ps1

Runs six read-only checks against an environment to confirm the platform behaviours that the OData path (`Invoke-ProjectExport.ps1 -Mode OData` and its entity resolution) depends on, and writes the evidence as a JSON file plus a Markdown summary to keep with the environment's notes.  Run it once per environment before relying on the OData path there; nothing is created or changed in D365.

| Probe | What it checks |
|---|---|
| V1 | `/Metadata/DataEntities` exposes `Name`, `PublicEntityName`, `PublicCollectionName`, `LabelId`, `DataServiceEnabled`, `DataManagementEnabled`, `EntityCategory`; records the row count and whether `$filter` works |
| V2 | `/Metadata/PublicEntities` returns `Properties[]` with `IsKey`, and `dataAreaId` appears on the company-specific entity but not the shared one |
| V3 | `/Metadata/Labels` accepts an `or`-chained `Id` filter with a `Language` filter |
| V4 | A DMF template line label matches the data entity's own label (reverse lookup by label text, with a forward-lookup fallback) |
| V5 | `cross-company=true` plus `$filter=dataAreaId eq '<LE>'` returns that company's rows; also records what the same query returns without `cross-company` |
| V6 | Device-code sign-in with `offline_access` returns a `refresh_token` (only its presence and length are recorded, never the value) |

#### Parameters

| Parameter | Required | Default | Description |
|---|---|---|---|
| `-EnvironmentUrl` | Yes | — | D365 base URL |
| `-TenantId` | Yes | — | Entra tenant ID or domain |
| `-LegalEntityId` | Yes | — | Company for the cross-company probe. Use one that is **not** your default company and has rows in `-CompanyCollection` |
| `-SharedEntity` | No | `Currency` | Public entity name of an entity without `dataAreaId` |
| `-CompanyEntity` | No | `CustomerGroup` | Public entity name of a company-specific entity |
| `-CompanyCollection` | No | `CustomerGroups` | Collection (entity set) name for the company-specific entity |
| `-Language` | No | `en-US` | Label language |
| `-SampleSize` | No | `5` | Rows sampled per probe (1–50) |
| `-OutputPath` | No | `$env:TEMP` | Where the `.json` and `.md` files go (`<WorkPath>\reports` with a work path); pass `''` for console only |
| `-AuthMode` | No | `Auto` | `Auto` opens the browser on an interactive desktop and falls back to the device code; `Browser`; `DeviceCode` (SSH, servers without a browser) |
| `-LogPath` | No | auto | Transcript path (in `-OutputPath`, `$env:TEMP` when that is `''`, or `<WorkPath>\logs`); pass `''` to suppress |
| `-WorkPath` | No | `$env:DMF_WORKPATH` | [Working directory](#working-directory): results go to `reports\` and the log to `logs\` under it |
| `-MaxRetries` | No | `1` | Retry limit for transient REST failures (0–10) |
| `-WhatIf` | No | off | List the requests that would be made; no sign-in, no API calls |
| `-PassThru` | No | off | Emit one object per probe: `Id, Title, Result, Detail, ElapsedMs, Requests, Observed` |

Each probe reports `PASS`, `FAIL`, `INCONCLUSIVE` (the environment could not give a clear answer, usually because a chosen entity has no data), or `SKIP`.

#### Examples

```powershell
# Run all probes and keep the results with the environment's notes
.\Invoke-EnvironmentProbe.ps1 `
    -EnvironmentUrl 'https://contoso-uat.sandbox.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'USMF' `
    -OutputPath     'C:\DMF\probes'
```

```powershell
# CustomerGroups is empty in this company -- probe with vendor groups instead
.\Invoke-EnvironmentProbe.ps1 `
    -EnvironmentUrl    'https://contoso.operations.dynamics.com' `
    -TenantId          'contoso.onmicrosoft.com' `
    -LegalEntityId     'DEMF' `
    -CompanyEntity     'VendorGroup' `
    -CompanyCollection 'VendorGroups'
```

```powershell
# Preview the requests without signing in
.\Invoke-EnvironmentProbe.ps1 `
    -EnvironmentUrl 'https://contoso.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'USMF' `
    -WhatIf
```

---

## Templates

A **template** is a folder under `resources/` that contains a `Manifest.xml` in the DMF package-manifest format — the same file D365 writes into every exported package.  If `.xlsx` files are present alongside, the folder is also an importable **package** for `Invoke-BaselineImport.ps1`; without them it is a template only (the import menu shows it as *Template only*).  The folder name is the template ID used in menus, `-TemplateName`, and DMF project names.

Ways to get templates:

- **Capture from an environment** with `Export-TemplateDefinition.ps1` — including Microsoft's defaults after *Load default templates*.
- **Drop an expanded export** (`Expand-ExportedPackages.ps1` output) under `resources/`.
- **Author one by hand.**  Only `EntityName` and the three ordering values are required per line; everything else takes defaults.  `TargetEntity` (the AOT entity name) is optional — the OData path resolves it.  `resources/900 - Open transactions` is a hand-authored example: six order entities, headers at level 10 and lines at level 20 (see [use case 2](docs/use-cases/02-open-transactions-prod-to-uat.md)).

```xml
<DataManagementPackageManifest xmlns="http://schemas.microsoft.com/dynamics/2015/01/DataManagement">
  <DefinitionGroupName>Customer - Retail baseline</DefinitionGroupName>
  <Description>Retail setup needed before store go-live</Description>
  <PackageEntityList>
    <DataManagementPackageEntityData>
      <EntityName>Currencies</EntityName>
      <ExecutionUnit>1</ExecutionUnit>
      <LevelInExecutionUnit>10</LevelInExecutionUnit>
      <SequenceInLevel>10</SequenceInLevel>
    </DataManagementPackageEntityData>
  </PackageEntityList>
</DataManagementPackageManifest>
```

Validate a hand-written template without touching D365:

```powershell
.\Invoke-ProjectExport.ps1 -EnvironmentUrl 'https://x.operations.dynamics.com' -TenantId 'x' -LegalEntityId 'USMF' -TemplateName 'Customer - Retail baseline' -WhatIf
```

A manifest that is valid as a template may be too thin to import as a package (no field maps); that is fine — data files only ever come from D365 exports, which carry full manifests.  Set `<Disable>true</Disable>` on a line to leave it out of exports and pulls without deleting it (`-IncludeDisabled` restores it).

### OData variants

A `<template> (OData)` folder is a generated companion holding only the entities of that template that are reachable over OData, produced by [`New-ODataTemplates.ps1`](#new-odatatemplatesps1).  They are marked `"origin": "custom"` with `"appliesTo": "OData"` and each records, in its `template.json`, exactly which entities were dropped and why.

**`Invoke-ProjectExport.ps1` lists only the templates that suit the transport**, so the menu and `-All` show one coherent set rather than every folder twice:

| `-Mode` | Shown | Hidden |
|---|---|---|
| `Dmf` | the source templates | the `(OData)` companions — subsets built for the other transport |
| `OData` | the companions, plus any template with no companion that still has OData-readable entities | source templates that have a companion, and templates with nothing readable over OData at all (`022 - Workflow`) |

Whether a template has anything readable is decided from `entity-map.json`, so a hand-authored template that has never been through the generator still appears in OData mode as long as its entities resolve.

`-TemplateName` always resolves against the **full** list, so you can name a hidden template and it will run — with a note telling you what you are getting:

```powershell
# works, and points out that '130 - Tax (OData)' is the OData-ready companion
.\Invoke-ProjectExport.ps1 ... -Mode OData -TemplateName '130 - Tax'

# works, and warns that the companion is a subset of the full template
.\Invoke-ProjectExport.ps1 ... -Mode Dmf -TemplateName '130 - Tax (OData)'
```

### The entity catalog

`resources/entity-catalog.json` is a committed data file describing every D365 F&O data entity for one application version (its `sourceVersion` field says which): the DMF label, the AOT entity name, whether the entity is reachable over OData, its collection name, key fields, company context and backing table.

It exists because the running environment cannot answer those questions cheaply.  `/Metadata/Labels` serves one label per call and refuses `$filter` with HTTP 501, so resolving a large template that way is slow — and no endpoint describes an entity that is **not** OData-enabled, which is exactly what you need to know to tell whether a template can be pulled at all.

Two things use it: `entity-map.json` was seeded from it, and [`New-ODataTemplates.ps1`](#new-odatatemplatesps1) reads it to decide which entities go into each `(OData)` template.  Nothing at run time depends on it.

The catalog was generated from the AOT metadata of a development box (`PackagesLocalDirectory`), which most people do not have — that is the point of committing the output.  It is version-specific: after a platform upgrade the entity set drifts, and ISV or custom entities in your environment will not appear in it at all.  The live Metadata service remains the authority for any one environment, and entities the catalog does not cover fall back to it automatically.

### Custom templates

Mark a hand-authored folder as **custom** with a `template.json` sidecar next to the manifest:

```json
{
  "schemaVersion": 1,
  "templateId": "900 - Open transactions",
  "origin": "custom",
  "description": "Open sales orders, open purchase orders and transfer orders not yet shipped",
  "notes": "Hand-authored. Status filters must be set on the export data project."
}
```

What the marker does:

- menus show the folder as `<name>  [custom]` (`Invoke-BaselineImport.ps1`) or `custom, N lines` (`Invoke-ProjectExport.ps1`), and `Get-TemplateInfo` / `Get-PackageInfo` expose `Origin` and `IsCustom`;
- `Export-TemplateDefinition.ps1` never overwrites it, not even with `-Force` (status `Skipped-Custom`), so an environment template that happens to share the name cannot replace your work;
- folders the capture script writes carry `"origin": "captured"` instead and are refreshed by re-capture; a folder without a sidecar is `unknown`.

The step-by-step authoring guide — choosing entities and their order, writing the manifest, validating it offline, and turning it into a package with a first export — is [Creating a custom package](docs/custom-packages.md).

### Entity resolution and `entity-map.json`

The OData path needs, for each DMF entity label, the AOT entity name, the OData collection, the key fields and whether the entity is company-specific.  `resources/entity-map.json` caches all of that, keyed by label:

```json
"Currencies": {
  "targetEntity": "CurrencyEntity",
  "publicEntityName": "Currency",
  "publicCollectionName": "Currencies",
  "dataServiceEnabled": true,
  "companySpecific": false,
  "keyFields": [ "CurrencyCode" ],
  "source": "metadata",
  "resolvedFrom": "contoso-uat",
  "resolvedAt": "2026-09-04T19:40:11Z"
}
```

Resolution order: the map; then the F&O Metadata service.  With a `TargetEntity` the lookup is direct (`/Metadata/DataEntities`).  With only a label it is indirect, because the service refuses filters on `/Metadata/Labels` and only serves one label per call (`Labels(Id='…',Language='…')`): the resolver picks the data entities whose AOT name shares words with the label, reads just those labels, and accepts an exact match.  Misses are reported as `Unresolved` and skipped.

**The map ships pre-seeded.**  `entity-map.json` already carries every entity the shipped templates use — about 1,500 of them — resolved from [the entity catalog](#the-entity-catalog), so a fresh clone resolves them with no sign-in and no Metadata-service calls.  You only need the steps below for entities the catalog does not cover, such as ISV or custom entities in your own environment:

**Seed before you resolve.**  Every exported package's `Manifest.xml` already names the `TargetEntity` for each line, so the cheapest and most reliable way to fill the map is to harvest your expanded exports first:

```powershell
.\Export-TemplateDefinition.ps1 -EnvironmentUrl 'https://x.operations.dynamics.com' -TenantId 'x' -SeedFromPath 'C:\DMF\Packages'
```

No sign-in is needed for that; afterwards resolution only has to look up collections and keys.  The map is committed so a fresh clone works offline for known entities.  To pin a mapping by hand, edit the entry and set `"source": "manual"` — resolution never overwrites a manual entry (`-RefreshEntityMap` re-queries everything else).  Entities with `"dataServiceEnabled": false` are not OData-enabled and are reported as `NotPublic`; use the DMF path for those.

---

## OData snapshots

`Invoke-ProjectExport.ps1 -Mode OData` writes one JSON file per entity under `data/<environment>/<legal entity>/` (`<WorkPath>\snapshots\<environment>\<legal entity>\` with a [work path](#working-directory)), where `<environment>` is the first label of the URL host (`contoso-uat.sandbox.operations.dynamics.com` → `contoso-uat`).  A re-pull overwrites in place.  The folder is git-ignored because it holds real business data.

```
data/contoso-uat/USMF/
├── _pull.json             run index: per-entity status (Pulled, NotPublic, Unresolved, Disabled, Failed, Truncated), templates, timestamps
├── Currencies.json
├── Countryregions.json    "Country/regions" with the slash removed, as D365 names its files
└── ...
```

Each entity file carries an envelope (`entity`, `collection`, `legalEntity`, `companySpecific`, `keyFields`, `pulledAt`, `recordCount`, `truncated`, `fields`) and the OData rows verbatim under `records`, sorted by key.  Company-specific entities are read with `cross-company=true` and a `dataAreaId` filter so the folder really contains that company's rows.  `_pull.json` is merged on every run, so a folder can be built up from several templates over time; a failed pull keeps the previous good file and records the failure.

These folders are the input to `Compare-EnvironmentData.ps1`.

**Snapshots from DMF packages.**  `ConvertFrom-DmfPackage.ps1` writes the same files from expanded DMF exports.  The envelope is identical, with `collection` and `environmentUrl` null, `pulledAt` set to the export time from the package name, and two extra properties: `source: "dmf-package"` and, when known, `entityCategory`.  Each `_pull.json` entry also carries `source`, `package` and `entityCategory`, plus `keyless` (the reason) for an entity without a usable key; `lastRun` carries `source` and the list of `packages` used.  Statuses added: `NoDataFile` (listed in a manifest, no data file in the package) and `Unsupported` (a non-Excel data file).

---

## Use cases

The end-to-end guides in `docs/use-cases/` walk through the scripts in the order a real migration uses them, with the decisions that matter at each step:

- **[Copy one company's setup data from one production environment to another](docs/use-cases/01-master-data-prod-to-prod.md)** — export the numbered setup templates for a company with `Invoke-ProjectExport.ps1 -All`, decide which lines must not move (number sequences, users, legal entities, system parameters), import them in dependency order with `Invoke-BaselineImport.ps1`, read the job report, and prove convergence with an OData pull of both environments and `Compare-EnvironmentData.ps1 -FailOnDifference`.
- **[Copy open transactions from production into UAT](docs/use-cases/02-open-transactions-prod-to-uat.md)** — open sales orders, open purchase orders and unshipped transfer orders through the hand-authored `900 - Open transactions` template.  Explains where the status filters live (in the data project, not the template), how to export a filtered project repeatedly with `Invoke-TemplateExport.ps1`, what to review before importing (partial deliveries, order numbers, dates), and how to read the job report.
- **[Compare one data package between two environments](docs/use-cases/03-compare-a-package-between-environments.md)** — pull the package from both sides with `-Mode OData`, run `Compare-EnvironmentData.ps1 -Template`, and read the console table, the per-package roll-up, the HTML report and the CSV / JSON outputs.  Covers what to ignore, key overrides, two companies in one environment, before/after snapshots, and `-FailOnDifference` as a gate.
- **[Compare a whole legal entity between two environments](docs/use-cases/04-compare-a-legal-entity-between-environments.md)** — pull every template from both environments with `-All -Mode OData`, check what could not be pulled, compare, and keep the evidence.  Covers duplicate keys, shared entities that hold other companies' rows, and masked data in UAT.

The first two scenarios can start from a template of your own; [Creating a custom package](docs/custom-packages.md) shows how to author one, mark it custom, and validate it offline.  The generic [migration pipeline](#full-migration-pipeline) below is the skeleton both guides follow.

---

## Full migration pipeline

Use this workflow to copy data from one D365 environment (or legal entity) to another, with a local review stage in the middle and a post-import verification step.

```mermaid
flowchart TD
    source[("Source environment / legal entity")]
    downloads["C:\DMF\Downloads<br/>Option A: extracted package folders<br/>Option B: zip files"]
    packages["C:\DMF\Packages<br/>subfolders with Manifest.xml + xlsx"]
    reviewed["C:\DMF\Packages (reviewed)"]
    target[("Target environment / legal entity")]
    report["Get-ExecutionJobReport.ps1<br/>correct errors, repeat Step 4 as needed"]

    source -- "Step 1: Export" --> downloads
    downloads -- "Step 2: Extract (Option B only)" --> packages
    packages -- "Step 3: Review / edit xlsx files" --> reviewed
    reviewed -- "Step 4: Import" --> target
    target -- "Step 5: Verify results" --> report
    report -. "fix the xlsx, repeat Step 4" .-> reviewed
```

### Step 1 — Export from source

**Option A — build a project from template lines, then export** (recommended; works for every template because it creates the data project it needs):

```powershell
.\Invoke-ProjectExport.ps1 `
    -EnvironmentUrl 'https://source.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'DAT' `
    -DownloadPath   'C:\DMF\Downloads' `
    -All `
    -Force
```

**Option B — export directly from a template** (fewer API calls, but only works for templates that already have an identically-named data project — see the note under [`Invoke-TemplateExport.ps1`](#invoke-templateexportps1)):

```powershell
.\Invoke-TemplateExport.ps1 `
    -EnvironmentUrl 'https://source.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'DAT' `
    -DownloadPath   'C:\DMF\Downloads' `
    -Force
```

Without `-All` or `-TemplateName`, all templates are listed in an interactive menu.  Select the ones you want (individual numbers, ranges like `1-5`, comma-separated list, or `A` for all).  Option A leaves one **extracted package folder** per template under `C:\DMF\Downloads` (the zip is removed once extracted); Option B leaves the zips.

For a whole-environment sweep, lower `-PollIntervalSeconds` (e.g. `10`) so completed jobs are detected promptly.  Sign-in happens once; the token is renewed silently for as long as the run takes (see [Authentication](#authentication)).

### Step 2 — Extract for review  (Option B only)

Option A's output is already extracted — skip to Step 3.  For zips from Option B or from another source:

```powershell
.\Expand-ExportedPackages.ps1 `
    -SourcePath      'C:\DMF\Downloads' `
    -DestinationPath 'C:\DMF\Packages' `
    -Force
```

Each zip becomes a subfolder under `C:\DMF\Packages` (created if missing).  The subfolder contains `Manifest.xml`, `PackageHeader.xml`, and one xlsx file per entity.

### Step 3 — Review and edit

Open the xlsx files in any spreadsheet application and make changes as needed — filter rows, update values, add or remove records.  The manifest does not need to be edited; `Invoke-BaselineImport.ps1` rebuilds it automatically.

### Step 4 — Import into target

```powershell
.\Invoke-BaselineImport.ps1 `
    -EnvironmentUrl 'https://target.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'USMF' `
    -ResourcesPath  'C:\DMF\Packages'
```

The script scans `C:\DMF\Packages`, presents a selection menu, builds upload zips with optimised entity ordering, and imports each one into the target legal entity.

### Step 5 — Verify results and correct errors

After importing, run `Get-ExecutionJobReport.ps1` against the target environment to see a colour-coded summary of every entity's staging and target status:

```powershell
.\Get-ExecutionJobReport.ps1 `
    -EnvironmentUrl 'https://target.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -IssuesOnly
```

Red rows indicate entities with staging or target errors that require manual data correction.  Correct the source xlsx files for those entities, then re-run `Invoke-BaselineImport.ps1` for the affected packages.  Repeat Steps 4–5 until the report shows no issues.

---

### Direct zip transfer (skip the review step)

If you want to copy packages from one environment to another without opening the files, use `Invoke-PackageUpload.ps1` directly on the downloaded zips:

```powershell
# Step 1 — export and download  (same as above)
.\Invoke-TemplateExport.ps1 `
    -EnvironmentUrl 'https://source.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'DAT' `
    -DownloadPath   'C:\DMF\Downloads' `
    -Force

# Step 2 — upload directly (no extraction needed)
.\Invoke-PackageUpload.ps1 `
    -EnvironmentUrl 'https://target.operations.dynamics.com' `
    -TenantId       'contoso.onmicrosoft.com' `
    -LegalEntityId  'USMF' `
    -UploadPath     'C:\DMF\Downloads' `
    -Force
```

---

## Entity execution ordering

`Invoke-BaselineImport.ps1` applies an execution ordering to each entity in the manifest before uploading.  This ensures that prerequisite entities (currencies, legal entities, address formats) are imported before the records that depend on them.

Each entity is assigned three values:

| Value | Meaning |
|---|---|
| `ExecutionUnit` (EU) | Processing group — all levels in one EU complete before the next EU starts |
| `LevelInExecutionUnit` (LV) | Sequential level within an EU |
| `SequenceInLevel` (SEQ) | Parallel execution slot within a level — entities sharing the same EU+LV+SEQ run concurrently |

The built-in defaults cover the most common D365 foundation entities.  Any entity not found in the defaults table keeps the values from its `Manifest.xml`.

### Customising order with ordering.json

Place an `ordering.json` file inside a package folder to override or extend the built-in defaults for that specific package.  Package-level entries take precedence over built-in values.

```json
{
  "My Custom Entity": { "EU": 1, "LV": 20, "SEQ": 60 },
  "Another Entity":   { "EU": 1, "LV": 20, "SEQ": 70 }
}
```

The file is optional.  If absent, only built-in defaults are applied.

---

## Library modules

The `lib/` folder contains helpers that are dot-sourced by the main scripts.  They are not intended to be called directly.

### DmfOutput.ps1

Console output and transcript helpers.

| Function | Description |
|---|---|
| `Write-Banner` | Prints the script title banner |
| `Write-Rule` | Prints a horizontal rule with an optional label |
| `Write-Step` | Cyan section heading |
| `Write-Info` | Gray informational line |
| `Write-Detail` | Dark gray detail line |
| `Write-OK` | Green success message |
| `Write-Warn` | Yellow warning message |
| `Write-Fail` | Red failure message |
| `Format-Elapsed` | Formats a `TimeSpan` as `2h 5m 30s` / `12m 4s` / `45s` |
| `Stop-RunTranscript` | Stops the PowerShell transcript if one is active |

### DmfRequest.ps1

`Invoke-DmfRequest` — wraps `Invoke-RestMethod` with:
- Automatic retry with exponential back-off **plus jitter** for HTTP 5xx, 408, and network errors
- Dedicated HTTP 429 (throttling) handling — see below
- OData / D365 error detail extraction from response bodies
- Non-retryable treatment of HTTP 401 and other 4xx responses

`Invoke-DmfDownload` — wraps `Invoke-WebRequest -OutFile` with the same retry policy, for package downloads from Azure blob storage (which throttles independently of the D365 API). Suppresses the PS progress bar and clears any partially written file before a retry, so a truncated download is never mistaken for a good one.

#### HTTP 429 handling

Throttling is treated as its own error class rather than as just another transient fault:

| Behaviour | Detail |
|---|---|
| Server hint honoured exactly | `Retry-After` in either spec form — delta-seconds (`120`) or HTTP-date (`Wed, 21 Oct 2015 07:28:00 GMT`) — plus `x-ms-retry-after-ms` (Dataverse / Power Platform), which takes precedence when present |
| Separate retry budget | A throttling storm no longer consumes the allowance reserved for genuine 5xx/network faults, and vice versa |
| Bounded waiting | Any single wait is capped, and a total throttle-wait budget stops a run hanging indefinitely behind an unhealthy endpoint |
| Jittered fallback | When the server sends no hint, back-off uses equal jitter so parallel exports don't resynchronise and re-throttle the endpoint together |

Device-code sign-in also handles throttling: the RFC 8628 `slow_down` signal (and a 429 on the token endpoint) now lengthens the polling interval instead of aborting sign-in.

Retry policy is overridable by setting these before the first request:

| Variable | Default | Purpose |
|---|---|---|
| `$Script:MaxRetries` | 3 | Transient (5xx / 408 / network) retries |
| `$Script:ThrottleMaxRetries` | 6 | HTTP 429 retries |
| `$Script:MaxRetryAfterSeconds` | 300 | Ceiling on any single wait |
| `$Script:MaxThrottleWaitSeconds` | 900 | Total time spent waiting out throttling |

### DmfPackage.ps1

| Export | Description |
|---|---|
| `$entityOrdering` | Ordered hashtable of built-in EU/LV/SEQ defaults |
| `Get-PackageInfo` | Inspects a package folder and returns metadata |
| `Resolve-EntityOrdering` | Merges built-in defaults with a package's `ordering.json` |

### DmfZip.ps1

`Get-ZipPackageInfo` — opens a DMF zip and returns metadata read from the embedded `Manifest.xml`: definition group name, entity count, and validation status.  Used by both `Invoke-PackageUpload.ps1` and `Expand-ExportedPackages.ps1`.

### DmfAuth.ps1

| Function | Description |
|---|---|
| `Connect-DmfEnvironment` | Device-code sign-in (with `offline_access`); returns a `Dmf.Session` object holding the tokens, expiry and environment name |
| `Get-DmfAuthHeaders` | `@{ Authorization = 'Bearer …' }`, renewing the token first when fewer than 5 minutes remain and a refresh token is available |
| `Test-DmfTokenExpiry` | Warns (or refreshes) as expiry approaches; `$false` only when the token is dead and cannot be renewed |
| `Get-DmfEnvironmentName` | Folder-safe name from the URL host (`contoso-uat.sandbox.…` → `contoso-uat`) |

Scripts set `$Script:DmfSession = $session` once after sign-in; `Invoke-DmfRequest` then stamps the current token onto every request to that environment that carries an `Authorization` header.  Blob-storage SAS uploads and token-endpoint calls are never touched.

### DmfOData.ps1

| Function | Description |
|---|---|
| `Get-DmfODataAll` | Follows `@odata.nextLink` and emits every item; `-MaxItems` cap and `-OnPage` progress callback |
| `New-DmfODataUri` | Builds `/data/…` or `/Metadata/…` URLs with `$filter`, `$select`, `$top`, `$count`, `cross-company` |
| `ConvertTo-DmfODataLiteral` | Doubles single quotes for `$filter` literals |
| `Get-DmfODataValue` | The `value` items of a response (wrap in `@()`) |

### DmfTemplate.ps1

| Function | Description |
|---|---|
| `Get-TemplateFolders` / `Get-TemplateInfo` | Discover template folders and describe them (entity count, data present, warnings, cache-resolved count) |
| `Read-DmfManifest` | Parse `Manifest.xml` into line objects with defaults applied (UTF-16 or UTF-8) |
| `Test-DmfManifest` | Structural warnings: missing names, duplicates, non-integer ordering, bad booleans |
| `ConvertTo-DmfTemplateLine` | Manifest lines → the `DefinitionGroupTemplateLines` shape used to post project lines |
| `New-DmfManifestDocument` / `Write-DmfManifest` / `Write-DmfPackageHeader` | Build and write manifests in D365's UTF-16 LE format; D365-generated lines are re-emitted verbatim |
| `Read-TemplateSidecar` / `Write-TemplateSidecar` | `template.json` |
| `ConvertTo-DmfSafeFileName` | Strips the characters D365 strips from file names |

### DmfMetadata.ps1

| Function | Description |
|---|---|
| `Get-DmfEntityMap` / `Save-DmfEntityMap` | Load and merge-save `entity-map.json` (atomic write; manual entries protected) |
| `Resolve-DmfEntity` | Label → AOT name → collection, keys, company flag; cache first, then the Metadata service; `-Offline` for cache only |
| `Update-DmfEntityMapFromManifests` | Harvest `EntityName → TargetEntity` from manifests on disk |
| `Get-DmfMetadata*` / `Find-DmfMetadataLabelIds` | Thin wrappers over `/Metadata/DataEntities`, `/Metadata/Labels`, `/Metadata/PublicEntities` |

### DmfPull.ps1

| Function | Description |
|---|---|
| `Invoke-DmfEntityPull` | Read one entity for one company (adds `cross-company=true` + `dataAreaId` filter when needed) |
| `Write-DmfEntitySnapshot` / `Read-DmfEntitySnapshot` | The per-entity JSON file (records verbatim, sorted by key, atomic write) |
| `Read-DmfPullIndex` / `Set-DmfPullIndexEntry` / `Write-DmfPullIndex` | The `_pull.json` run index |
| `Get-DmfPullFolder` / `Get-DmfSnapshotFileName` | Paths |

### DmfXlsx.ps1

A minimal `.xlsx` reader (System.IO.Compression and XmlReader; no Excel, COM or ImportExcel).

| Function | Description |
|---|---|
| `Read-DmfXlsxTable` | One sheet as `Columns` (row 1) and `Records` (one object per non-empty row, every column present, values as text).  Handles shared strings, inline strings, rich-text runs, booleans, numbers as raw text, empty cells and gaps in cell references; picks the sheet named in the manifest (`Customer_groups$`) or the first |
| `Get-DmfXlsxSheetNames` | Sheet names in workbook order |
| `ConvertFrom-DmfCellReference` / `ConvertTo-DmfColumnLetter` | `AB12` to a zero-based column index and back |

### DmfPackageSnapshot.ps1

| Function | Description |
|---|---|
| `Invoke-DmfPackageConversion` | The whole conversion for one environment and company (used by `ConvertFrom-DmfPackage.ps1`) |
| `Write-DmfPackageEntitySnapshot` | `<Entity>.json`: the `Write-DmfEntitySnapshot` envelope plus `source` and `entityCategory` |
| `Resolve-DmfPackageKeyFields` | Known key fields matched to the sheet's columns, or keyless with the reason |
| `Resolve-DmfPackageTemplate` / `Split-DmfPackageFolderName` / `ConvertTo-DmfPackageSafeName` | Package folder and manifest to template, company and export time |
| `Get-DmfTemplateCategoryMap` | Entity label to `entityCategory` from `template.json` |

### DmfProject.ps1

Lifecycle of the data projects `Invoke-ProjectExport.ps1` creates in Dmf mode: `Get-DmfProjectName`, `Get-DmfProjectUri`, `Clear-DmfExistingProject` (delete a same-named project before creating one), `Invoke-DmfProjectCleanup` (remove the project this run created, or record that it was kept; a failed DELETE is returned, never thrown), `Get-DmfProjectCleanupAction`, `Get-DmfProjectLeftover` and `Format-DmfProjectLeftover` (the end-of-run list of projects that could not be removed).

### DmfCompare.ps1

| Function | Description |
|---|---|
| `ConvertTo-DmfComparableValue` | Value normalisation (blanks, booleans, numbers, dates, the 1900 sentinel) |
| `Resolve-DmfDuplicateKeyRecords` | Matches the records of both sides that share one key |
| `Compare-DmfEntityRecords` | Added / Removed / Changed / unchanged for two record sets, plus schema drift and key collisions |
| `Get-DmfStaleFileReason` | Whether a snapshot file is left over from before a failed pull |
| `Compare-DmfSnapshotFolders` | The same for every entity in two folders, with coverage reasons from `_pull.json` |
| `ConvertTo-DmfCompareFindings` | Flat finding objects for CSV |
| `Get-DmfCompareDefaultIgnores` / `Test-DmfIgnoredField` | The ignore list |

Field names are matched without regard to case throughout, so a DMF column (`NAME`) and an OData property (`Name`) are one field, compared once.

### DmfChangeList.ps1

The change-list report (`Compare-EnvironmentData.ps1 -ReportStyle ChangeList`): `New-DmfChangeList` sorts each compared entity into Apply, Review, Listed, Do not apply or counts only, by its category and the `-ListOnly` / `-DoNotApply` patterns; `ConvertTo-DmfChangeListHtml` renders the page; `Resolve-DmfChangeListMaskPatterns`, `Test-DmfChangeListPattern` and `ConvertTo-DmfMaskedValue` handle masking; `Get-DmfChangeListDefaultMaskFields` and `Get-DmfChangeListDefaultDoNotApply` return the default lists.

### DmfHtml.ps1

`ConvertTo-HtmlEncoded`, `Get-DmfReportCss` and `New-DmfHtmlDocument` — shared styling so every HTML report in the toolset looks the same and stays self-contained (no external assets).

### DmfWorkPath.ps1

The [working directory](#working-directory): `Get-DmfWorkPath` (`-WorkPath`, else `$env:DMF_WORKPATH`, else `$null`; relative paths resolved against the current location), `Get-DmfWorkPathFolder` (`<WorkPath>\<downloads|snapshots|reports|logs|resources|temp>`, `-Create` to make it) and `Initialize-DmfWorkResources` (copy the repo's `resources/` into `<WorkPath>\resources` once, through a staging folder; a working copy with any content is never overwritten).

---

## Tests

`tests/` holds Pester 5 unit tests for the pure functions in `lib/`.  One of them reads the shipped `resources/entity-catalog.json` to confirm it still resolves a known entity.  Nothing in them talks to D365 or Entra: network calls are mocked, and fixtures under `tests/fixtures/` provide small manifests and two snapshot folders that differ in known ways.

`DmfXlsx.Tests.ps1` and `DmfPackageSnapshot.Tests.ps1` build their workbooks and packages from code (`tests/fixtures/packages/New-TestPackage.ps1`) into the Pester test drive, convert two made-up environments, and assert the exact findings of the comparison.  `DmfChangeList.Tests.ps1` renders the change list from `tests/fixtures/changelist/` (two folders that differ in every section, plus a small `resources/` for the `template.json` category fallback); `DmfProject.Tests.ps1` runs `Invoke-ProjectExport.ps1` end to end with sign-in and REST calls mocked, to check that each export's data project is removed.  `DmfWorkPath.Tests.ps1` checks, for every script, that its defaults land under `-WorkPath` and that a parameter given explicitly wins; one test points `$env:TEMP` and the current directory at empty folders and asserts that the offline runs write nothing outside the work path.

```powershell
Install-Module Pester -MinimumVersion 5.0 -Scope CurrentUser   # once
Invoke-Pester ./tests                                          # from the repo root
```

The suite passes on both Windows PowerShell 5.1 and PowerShell 7, which matters: 5.1 under `Set-StrictMode -Version Latest` has no `.Count` on scalars or `$null`, reads BOM-less files as ANSI, and leaves apostrophes unescaped in URLs — all of which the tests exercise.

### Acceptance test

`Invoke-AcceptanceTest.ps1` runs every script in every mode against a real environment, in dependency order, checks each outcome, and writes a report.  Each step runs the real script in a child PowerShell process with its console output captured to a per-step log; later steps consume earlier ones (the captured template drives the exports and the OData pull, the DMF project the export creates is what the template export exports, that zip is what gets expanded and import-validated, the pulled folders are what the diff compares).  A failing step does not stop the run; a step whose input is missing is skipped and says why.

```powershell
.\Invoke-AcceptanceTest.ps1 -Offline                 # parse, unit tests, every -WhatIf, the diff on fixtures; no sign-in
.\Invoke-AcceptanceTest.ps1 -EnvironmentUrl 'https://contoso-uat.sandbox.operations.dynamics.com' -TenantId 'contoso.onmicrosoft.com' -LegalEntityId 'USMF' -SecondLegalEntityId 'DAT'
.\Invoke-AcceptanceTest.ps1 -EnvironmentUrl ... -TenantId ... -LegalEntityId 'USMF' -WhatIf     # print the plan and the exact command lines
.\Invoke-AcceptanceTest.ps1 -EnvironmentUrl ... -TenantId ... -LegalEntityId 'USMF' -Steps 'capture', 'odata-*', 'compare'
```

| Parameter | Description |
|---|---|
| `-Offline` | Only the steps that need no environment |
| `-Steps` / `-SkipSteps` | Step names, wildcards allowed: `parse`, `pester`, `whatif`, `compare-fixtures`, `probe`, `capture`, `capture-all`, `seed`, `dmf-export-local`, `dmf-export-env`, `template-export`, `expand`, `import-whatif`, `upload-whatif`, `odata-pull`, `odata-pull-env`, `odata-pull-2`, `compare`, `auth-devicecode`, `import`, `upload`, `job-report` |
| `-SecondLegalEntityId` | Pulls a second company too and diffs it against the first |
| `-TemplateName` | Template used throughout (default `010 - System Setup`) |
| `-Full` | Adds `capture-all` (every template; long) |
| `-TestDeviceCode` | Adds one sign-in with `-AuthMode DeviceCode` (you type a code) |
| `-AllowImport` + `-ImportEnvironmentUrl` | Runs the real import and package upload into a **sandbox** and then the job report.  Refused against the source environment unless you add `-IReallyMeanTheSourceEnvironment` |
| `-WorkPath` | Scratch root (default `$env:DMF_WORKPATH` when set, else `$env:TEMP\DmfAcceptance_<timestamp>`); the repo's own `resources/` and `data/` are never touched |
| `-AuthMode`, `-PollIntervalSeconds`, `-ScriptHost` | Passed through / child host (`pwsh` or `powershell`) |

With `-AuthMode Auto` the browser opens once per online step.  The only thing an online run writes to the source environment is the DMF export project (`<template> <company>`): the `dmf-export-*` steps run `Invoke-ProjectExport.ps1 -KeepProject` because `template-export` exports that project, so it stays behind.  The summary names it (and `AcceptanceReport.md` records it under "Left in source") so it can be deleted by hand.  The summary is printed and saved as `reports\AcceptanceReport.md` and `.json` under the work path, next to a log per step and the HTML reports the steps produced.
