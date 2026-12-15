# Use case 4 — Compare a whole legal entity between two environments

The question is "how does company *USMF* in prod differ from USMF in UAT, across every template we have?"  The answer takes three commands: one OData pull per environment and one local compare, which writes the HTML report.  For a single package, use [use case 3](03-compare-a-package-between-environments.md); it also explains the report in more detail.

Every command below runs from the repository root.  Nothing here writes to D365.

**Validated 2026-12-13** by running the full chain into an empty folder, on PowerShell 7.6.  The figures on this page come from that run; the environment names are replaced.

| Step | Result | Time |
|---|---|---|
| Two pulls in parallel | 47 templates, 924 entities; 922 pulled in each environment | 17 minutes |
| Compare | 922 entities compared: 869 identical, 53 with changes | 2 minutes |

---

## How it works

```mermaid
flowchart LR
    prod[("prod")]
    uat[("uat")]
    snapProd["&lt;DataPath&gt;\contoso-prod\USMF<br/>_pull.json + one JSON file per entity"]
    snapUat["&lt;DataPath&gt;\contoso-uat\USMF<br/>_pull.json + one JSON file per entity"]
    compare["Compare-EnvironmentData.ps1"]
    report["reports\DMFDataDiff_&lt;timestamp&gt;.html<br/>logs\DMFDataDiff_&lt;timestamp&gt;.log"]

    prod -- "Invoke-ProjectExport.ps1 -All -Mode OData" --> snapProd
    uat -- "same command, other URL" --> snapUat
    snapProd --> compare
    snapUat --> compare
    compare --> report
```

The compare reads only the snapshot files.  It needs no sign-in, so it can be repeated at any time and gives the same result from the same files and scripts.

---

## Before you start

- **Choose a new, empty data folder for each run.**  When an entity fails to pull, an older file for it stays in the folder.  The compare still uses that file and flags the entity `StaleFile`, but its differences may be out of date.  An empty folder rules that out.
- **Keep OData pulls apart from converted DMF packages.**  A pull into a folder that already holds converted packages stops with a message naming `-DataPath`.  With a work path, both default to `<WorkPath>\snapshots`, so pass `-DataPath` if you use both methods.
- **Check the working resources.**  With `-WorkPath`, the pull reads templates from `<WorkPath>\resources`, a copy of the repo's `resources/` made on first use.  If its templates differ from the repo's, the run warns and lists them.  Copy the repo's over them if you want the current ones.
- **Stay at the browser for the first few minutes.**  Each pull opens one sign-in, which must be completed within 180 seconds.  The session then renews itself, so the rest of the run needs no one present.

---

## Step 1 — Pull both environments

Use two PowerShell windows to run the pulls in parallel.  Start the second one **a few seconds after the first**: log names only go down to the second, so two runs started together compete for the same file and one of them ends up without a log.

Window 1:

```powershell
$data = 'C:\DMF\snapshots-odata-20261213'     # new and empty

.\Invoke-ProjectExport.ps1 -WorkPath 'C:\DMF' -DataPath $data `
    -EnvironmentUrl 'https://contoso-prod.operations.dynamics.com' -TenantId 'contoso.onmicrosoft.com' `
    -LegalEntityId 'USMF' -All -Mode OData -AuthMode Browser -Force
```

Window 2:

```powershell
$data = 'C:\DMF\snapshots-odata-20261213'     # the same folder; each environment gets its own subfolder

.\Invoke-ProjectExport.ps1 -WorkPath 'C:\DMF' -DataPath $data `
    -EnvironmentUrl 'https://contoso-uat.sandbox.operations.dynamics.com' -TenantId 'contoso.onmicrosoft.com' `
    -LegalEntityId 'USMF' -All -Mode OData -AuthMode Browser -Force
```

One window works too: run the second command when the first finishes, and expect a second sign-in at that point.

Each pull ends with its totals:

```
  922 pulled  |  0 not OData-enabled  |  1 turned off  |  0 unresolved  |  1 failed
  Run index: C:\DMF\snapshots-odata-20261213\contoso-prod\USMF\_pull.json
```

**Exit code 1 means at least one entity failed, not that the pull was lost.**  Every entity that was pulled is on disk and can be compared.  Step 2 shows which ones are missing.

---

## Step 2 — Check what was not pulled

Do this before comparing, while a pull is still easy to repeat.  The report repeats the same information: an entity that could not be pulled from one environment, or from either, is listed under *Coverage* with the reason from each side.

```powershell
foreach ($name in 'contoso-prod', 'contoso-uat') {
    $index = Get-Content "$data\$name\USMF\_pull.json" -Raw | ConvertFrom-Json
    $index.entities.PSObject.Properties | Where-Object { $_.Value.status -ne 'Pulled' } |
        Select-Object @{ n = 'Environment'; e = { $name } }, Name,
                      @{ n = 'Status'; e = { $_.Value.status } }, @{ n = 'Reason'; e = { $_.Value.reason } }
}
```

The validation run listed two entities, each missing from both environments:

| Entity | Status | Cause |
|---|---|---|
| Financial dimensions | `Failed` in both | Not confirmed.  D365 returned HTTP 400 with no message text, and the entity is missing from the DMF packages too.  One possible cause is a financial dimension whose backing view (*Use values from*) is not valid, because D365 checks that view for each dimension it reads.  To find out, export only this entity in *Data management* and read the execution log |
| Catch weight item handling policy V2 | `Disabled` in one, `Failed` in the other | In one environment D365 reported that the entity has no tables, which the script reads as its configuration key being off.  The other returned HTTP 400 without any details, so there it counts as `Failed`.  The key is probably off there too, but that is not confirmed |

Other statuses are explained in [use case 3, step 1](03-compare-a-package-between-environments.md#step-1--pull-the-package-from-both-environments).

---

## Step 3 — Compare

```powershell
.\Compare-EnvironmentData.ps1 -WorkPath 'C:\DMF' -DataPath $data `
    -Reference 'contoso-prod/USMF' -Difference 'contoso-uat/USMF'
```

Reference is the baseline.  Rows found only in UAT are *Added*, rows found only in prod are *Removed*, and rows with the same key but different values are *Changed*.

The console prints one line per entity, the totals, the roll-up per template, and the path of the report:

```
  922 compared: 869 identical, 53 with changes  |  rows: +1315 -8554 ~1655  |  schema drift: 26  |  one side only: 0  |  not pulled on either side: 2  |  warnings: 9
...
[OK]   HTML report written : C:\DMF\reports\DMFDataDiff_20261213_173217.html
```

The HTML report shows the same totals in its summary cards.

---

## Step 4 — Read the result

Start with *Coverage*, then the entities that have a note, then the ones with the most rows.

- **`not pulled on either side`: the entity was not compared**, so the report says nothing about whether it differs.  It counts as a warning when a pull failed, and is grey when there was nothing to pull (not OData-enabled, or turned off, in both).
- **`StaleFile(side)`: the entity was compared with old data.**  Its last pull failed on that side, and a file from an earlier pull was still in the folder.  *Coverage* gives the date of the file and the reason.  Pull the entity again before relying on its differences.
- **`KeyCollision(n)`: some rows share a key.**  They are all compared, but a changed row among them shows as *Removed* plus *Added*.  See [Duplicate keys](#duplicate-keys) below.
- **`SchemaDrift(n)`** counts fields present on one side only.  When an entity has no rows on one side, that side has no fields either, so every field is reported as drift.  That is not a version difference.
- **Large *Removed* or *Added* counts on shared entities** can come from other companies.  *Number sequence code*, for example, holds every company's rows whichever company you pull.  Add `-Company USMF` to leave the others out:

  | Number sequence code | Rows compared (prod / UAT) | Added | Removed | Changed |
  |---|---|---|---|---|
  | without `-Company` | 36,357 / 32,634 | 3 | 3,726 | 268 |
  | `-Company USMF` | 20,311 / 20,191 | 1 | 121 | 36 |

- **Masked data in UAT.**  Email addresses blanked by a refresh appear as *Changed* where they are an ordinary field (513 rows in *Worker*), and as *Added* plus *Removed* where they are part of the key (519 of each in *Worker contacts*).

To look closer at a few entities without pulling again, run the compare with `-Entity 'Number sequence*'` or `-Template '010*'`.

### Duplicate keys

The stored key does not always identify one row: a product variant that exists in three versions has three rows with the same key.  Every row is compared all the same:

- Equal rows are matched one to one.
- Every other row is *Removed* if it is in the baseline, or *Added* if it is in the other environment.

Such rows are never shown as *Changed*, because the key does not say which of them belong together and the script does not guess.  The order in which the environments return the rows makes no difference.

In the validation run seven entities had the note.  Four of them had differences:

| Entity | Added | Removed | Changed |
|---|---|---|---|
| Product variants V2 | 4 | 0 | 0 |
| Released product variants V2 | 4 | 0 | 0 |
| Number sequence references | 13 | 3,664 | 61 |
| Party contacts | 588 | 586 | 0 |

These counts, and the totals of the whole run, equal a recount of the snapshot files made independently of the scripts.

To see field changes for these rows as well, run the compare again with a key that is unique:

```powershell
.\Compare-EnvironmentData.ps1 -WorkPath 'C:\DMF' -DataPath $data `
    -Reference 'contoso-prod/USMF' -Difference 'contoso-uat/USMF' `
    -KeyOverride @{
        'Product variants V2'          = 'ProductVariantNumber'
        'Released product variants V2' = 'dataAreaId', 'ItemNumber', 'ProductVariantNumber'
        'Number sequence references'   = 'ScopeType', 'ScopeValue', 'DataTypeName', 'NumberSequenceCode'
        'Party contacts'               = 'PartyNumber', 'Type', 'Description', 'Locator', 'IsPrimary'
    }
```

With these keys the four entities have no collisions.  A field that becomes part of the key can no longer show as *Changed*: the 61 changed number sequence references become 61 *Removed* plus 61 *Added*.

---

## Step 5 — Keep the evidence

`Compare-EnvironmentData.ps1` writes the report from the snapshot files.  Share the file as it was written.  If something in it is wrong, correct the pull, the parameters or the script and run the compare again; do not edit the HTML.

For a run that has to stand up to review, keep these together:

- the data folder, both `_pull.json` files included
- the report from `C:\DMF\reports` and the three logs from `C:\DMF\logs`
- the commit the scripts came from, and the report's hash:

```powershell
git rev-parse HEAD
git status --short          # anything listed is not in that commit
Get-FileHash 'C:\DMF\reports\DMFDataDiff_20261213_173217.html'
```

The snapshots hold business data in plain text, bank account numbers and personal data included.  Store them accordingly.

---

## When something goes wrong

| You see | Cause | Do |
|---|---|---|
| `No sign-in completed in the browser within 180 seconds` | the sign-in was not finished in time | run the same command again; nothing was pulled |
| the pull ends with exit code 1 | at least one entity is `Failed` | list them with step 2; the rest is usable |
| a pull has no log in `logs\` | two runs started in the same second | start them a few seconds apart |
| `... already holds snapshots from converted DMF packages` | `-DataPath` points at a DMF snapshot folder | use another `-DataPath` |
| `not pulled on either side` | the pull of that entity failed, or there was nothing to pull, in both environments | step 2; correct the cause and pull again |
| an entity you expect is not in the report | neither pull covered it: no template used for the pull contains it | add `-TemplateName` with a template that does, or check the name |
| `StaleFile` | the entity's last pull failed and an earlier file was still in the folder | pull it again, or pull into an empty folder |
| `entity-map.json` in `<WorkPath>\resources` changed after a pull | the pull saves the entities it resolved.  Where a label names several entities, the entry follows the template that resolved it last | expected; the repo's copy is not touched |

---

## DMF export or OData

OData is the quicker way to a comparison, but it covers only OData-enabled entities.  The validation run compared 922 entities; a DMF comparison of the same two environments covered 1,463.  Use the DMF route (`-Mode Dmf`, then `ConvertFrom-DmfPackage.ps1`, then the same compare) when the entities OData cannot read matter.  The README's [Working directory](../../README.md#working-directory) section has the commands.
