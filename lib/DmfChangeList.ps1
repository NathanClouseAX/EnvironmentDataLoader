<#
.SYNOPSIS
    Change-list report for Compare-EnvironmentData.ps1 -ReportStyle ChangeList:
    the differences between two snapshot folders as a work list that people
    apply by hand in the reference environment.

.DESCRIPTION
    Dot-source this file (after DmfOutput.ps1, DmfTemplate.ps1, DmfPull.ps1,
    DmfCompare.ps1 and DmfHtml.ps1) to import:

        Get-DmfChangeListDefaultMaskFields  -- field patterns masked by default
        Get-DmfChangeListDefaultDoNotApply  -- environment-specific entity labels
        Test-DmfChangeListPattern           -- wildcard match (case-insensitive)
        ConvertTo-DmfMaskedValue            -- '<bullets>1234': only the last 4 characters
        Get-DmfChangeListAction             -- Added / Removed / Changed in plain words
        Read-DmfSnapshotEnvelopeExtras      -- entityCategory and application version from a snapshot file
        Get-DmfChangeListTemplateCategories -- entity label -> entityCategory from resources/<template>/template.json
        Resolve-DmfEntityCategory           -- envelope, then _pull.json entry, then template.json
        Get-DmfChangeListBucket             -- Apply | Review | ListOnly | DoNotApply | CountOnly
        Get-DmfChangeListSideInfo           -- environment / legal entity / pull time of one side
        New-DmfChangeList                   -- the bucketed model built from a comparison
        ConvertTo-DmfChangeListHtml         -- the self-contained HTML page

    Direction
    ─────────
    Folder 1 (Reference) is the environment to be changed; folder 2
    (Difference) is the source of truth.  Added = present in folder 2, missing
    from folder 1, so the action is "Add to reference".

    Buckets
    ───────
      DoNotApply  entity label matches a -DoNotApply pattern (checked first)
      ListOnly    entity label matches a -ListOnly pattern
      Apply       category Parameters or Reference
      Review      category Master, or no / unrecognised category ("Category unknown")
      CountOnly   category Document or Transaction (counts in the summary only)

    Category comes from the snapshot envelope's optional 'entityCategory'
    property (Difference side first); when neither side's file has one, from
    an 'entityCategory' on the entity's _pull.json entry; then from the
    'entityCategory' of the matching line in resources/<template>/template.json
    for each template the pull index lists for the entity.

    Masking
    ───────
    Values of fields matching the mask patterns are rendered as four bullets
    followed by their last 4 characters; values shorter than 5 characters are
    fully masked.  Masking is applied wherever a value is rendered -- the key
    column included -- so a masked value never reaches the page.
#>

$Script:DmfChangeListDefaultMaskFields = @(
    # Unambiguous names, masked in every entity.  OData property names; matching
    # is case-insensitive, so these also cover the upper-case DMF staging
    # columns of the same name (BANKACCOUNTNUMBER, ROUTINGNUMBER, IBAN ...).
    '*BankAccountNumber', '*RoutingNumber', '*BankRegistrationNumber',
    '*IBAN', '*SWIFTCode', '*BankContractAccount*', 'SWIFTNO',
    # Generic names, masked only in bank account entities ('<entity>::<field>').
    # Elsewhere ACCOUNTNUM and AccountNumber are customer, vendor or ledger
    # account IDs: the keys a person needs to find the record.
    '*bank account*::AccountNumber', '*bank account*::ACCOUNTNUM',
    '*bank account*::REGISTRATIONNUM', '*bank account*::SWIFT'
)

$Script:DmfChangeListDefaultDoNotApply = @(
    'User information',
    'Security user role association',
    'System security user role organization',
    'System security user role organization assignment',
    'Retail trial user role association',
    'Microsoft Entra ID Security groups',
    'Azure active directory applications',
    'Batch job',
    'Batch jobs history',
    'Batch server schedule',
    'Server configuration'
)

$Script:DmfChangeListMaskBullets = [string]::new([char]0x2022, 4)
$Script:DmfChangeListApplicationVersionNames = @('applicationVersion', 'appVersion', 'applicationBuildVersion', 'platformVersion')


function Get-DmfChangeListDefaultMaskFields {
    <# .SYNOPSIS  Field-name patterns masked in the change list unless -NoDefaultMask. #>
    return @($Script:DmfChangeListDefaultMaskFields)
}


function Get-DmfChangeListDefaultDoNotApply {
    <# .SYNOPSIS  Entity labels listed under "Do not apply" unless -NoDefaultDoNotApply. #>
    return @($Script:DmfChangeListDefaultDoNotApply)
}


function Test-DmfChangeListPattern {
    <#
    .SYNOPSIS  True when Name matches any wildcard pattern (case-insensitive).
    .OUTPUTS   [string] the first matching pattern, or $null.
    #>
    param([AllowNull()][AllowEmptyString()][string]$Name, [AllowNull()][AllowEmptyCollection()][string[]]$Patterns)
    if ([string]::IsNullOrEmpty($Name) -or $null -eq $Patterns) { return $null }
    foreach ($p in $Patterns) { if ($p -and $Name -like $p) { return $p } }
    return $null
}


function Resolve-DmfChangeListMaskPatterns {
    <#
    .SYNOPSIS  The field patterns that apply to one entity.
    .DESCRIPTION
        A mask pattern is either a field wildcard ('*IBAN'), which applies to
        every entity, or '<entity wildcard>::<field wildcard>'
        ('*bank account*::ACCOUNTNUM'), which applies only to matching entity
        labels.  Returns the field wildcards for Entity; with no entity, only
        the unscoped ones.  An unresolved scoped pattern never matches a field
        name, because field names contain no '::'.
    #>
    param([AllowNull()][AllowEmptyString()][string]$Entity, [AllowNull()][AllowEmptyCollection()][string[]]$Patterns)
    if ($null -eq $Patterns) { return ,@() }
    $out = [System.Collections.Generic.List[string]]::new()
    foreach ($p in $Patterns) {
        if (-not $p) { continue }
        $i = $p.IndexOf('::')
        if ($i -lt 0) { $out.Add($p); continue }
        if ($Entity -and $Entity -like $p.Substring(0, $i)) { $out.Add($p.Substring($i + 2)) }
    }
    return ,$out.ToArray()
}


function ConvertTo-DmfChangeListText {
    <#
    .SYNOPSIS  Display text for a field value: invariant numbers, ISO dates, compact JSON for nested values.
    #>
    param([AllowNull()]$Value)
    if ($null -eq $Value -or $Value -is [System.DBNull]) { return $null }
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    if ($Value -is [string]) { return $Value }
    if ($Value -is [DateTime]) {
        $text = $Value.ToString('yyyy-MM-ddTHH:mm:ss', $inv)
        if ($Value.Kind -eq [System.DateTimeKind]::Utc) { $text += 'Z' }
        return $text
    }
    if ($Value -is [DateTimeOffset]) { return $Value.ToString('yyyy-MM-ddTHH:mm:sszzz', $inv) }
    if ($Value -is [bool]) { return $(if ($Value) { 'true' } else { 'false' }) }
    if ($Value -is [array] -or $Value -is [System.Collections.IList] -or $Value -is [pscustomobject] -or $Value -is [hashtable]) {
        return ($Value | ConvertTo-Json -Compress -Depth 5)
    }
    if ($Value -is [System.IFormattable]) { return $Value.ToString($null, $inv) }
    return [string]$Value
}


function ConvertTo-DmfMaskedValue {
    <#
    .SYNOPSIS
        Masks a value: four bullets followed by its last 4 characters.
    .DESCRIPTION
        A value of fewer than 5 characters is fully masked (four bullets, so
        the length is not revealed either).  $null stays $null and an empty
        string stays empty: there is nothing to hide.
    .EXAMPLE
        ConvertTo-DmfMaskedValue '123456789'   # -> bullets + '6789'
    #>
    param([AllowNull()]$Value)
    $text = ConvertTo-DmfChangeListText -Value $Value
    if ($null -eq $text) { return $null }
    if ($text.Length -eq 0) { return '' }
    if ($text.Length -lt 5) { return $Script:DmfChangeListMaskBullets }
    return $Script:DmfChangeListMaskBullets + $text.Substring($text.Length - 4)
}


function Get-DmfChangeListAction {
    <#
    .SYNOPSIS  What a person does in the reference environment for one kind of difference.
    #>
    param([Parameter(Mandatory)][ValidateSet('Added', 'Removed', 'Changed')][string]$ChangeType)
    if ($ChangeType -eq 'Added')   { return 'Add to reference' }
    if ($ChangeType -eq 'Removed') { return 'Remove from reference' }
    return 'Change in reference'
}


function Read-DmfSnapshotEnvelopeExtras {
    <#
    .SYNOPSIS
        Reads the optional envelope properties Read-DmfEntitySnapshot does not
        return: entityCategory and an application version.
    .DESCRIPTION
        Looks in the part of the file before "records" first, so a large file
        is not parsed a second time; falls back to a full parse only when a
        property name appears after the records.
    .OUTPUTS
        [pscustomobject]  EntityCategory, ApplicationVersion (each '' when absent)
    #>
    param([Parameter(Mandatory)][string]$Path)
    $result = [pscustomobject]@{ EntityCategory = ''; ApplicationVersion = '' }
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return $result }
    $text = [System.IO.File]::ReadAllText((Convert-Path -LiteralPath $Path), [System.Text.Encoding]::UTF8)
    $cut  = $text.IndexOf('"records"', [System.StringComparison]::Ordinal)
    $head = if ($cut -ge 0) { $text.Substring(0, $cut) } else { $text }

    $wanted = @(@{ Prop = 'EntityCategory'; Names = @('entityCategory') }, @{ Prop = 'ApplicationVersion'; Names = $Script:DmfChangeListApplicationVersionNames })
    $needFull = $false
    foreach ($w in $wanted) {
        foreach ($n in $w.Names) {
            $m = [regex]::Match($head, '"' + [regex]::Escape($n) + '"\s*:\s*"((?:[^"\\]|\\.)*)"')
            if ($m.Success) { $result.($w.Prop) = [regex]::Unescape($m.Groups[1].Value); break }
            if ($cut -ge 0 -and $text.IndexOf('"' + $n + '"', $cut, [System.StringComparison]::Ordinal) -ge 0) { $needFull = $true }
        }
    }
    if ($needFull -and (-not $result.EntityCategory -or -not $result.ApplicationVersion)) {
        try {
            $raw = $text | ConvertFrom-Json
            foreach ($w in $wanted) {
                if ($result.($w.Prop)) { continue }
                foreach ($n in $w.Names) {
                    $p = $raw.PSObject.Properties[$n]
                    if ($null -ne $p -and $null -ne $p.Value -and [string]$p.Value) { $result.($w.Prop) = [string]$p.Value; break }
                }
            }
        } catch { Write-Warn "Could not read the envelope of '$Path': $($_.Exception.Message)" }
    }
    return $result
}


function Get-DmfChangeListTemplateCategories {
    <#
    .SYNOPSIS
        entity label -> entityCategory from resources/<template>/template.json.
    .PARAMETER Cache
        Optional hashtable reused across calls (keyed by template name).
    .OUTPUTS
        [hashtable] (case-insensitive); empty when the template has no template.json.
    #>
    param(
        [Parameter(Mandatory)][string]$ResourcesPath,
        [Parameter(Mandatory)][string]$Template,
        [hashtable]$Cache
    )
    if ($null -ne $Cache -and $Cache.ContainsKey($Template)) { return $Cache[$Template] }
    $map = [hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    $file = Join-Path (Join-Path $ResourcesPath $Template) 'template.json'
    if (Test-Path -LiteralPath $file -PathType Leaf) {
        try {
            $doc = [System.IO.File]::ReadAllText((Convert-Path -LiteralPath $file), [System.Text.Encoding]::UTF8) | ConvertFrom-Json
            $lines = $doc.PSObject.Properties['lines']
            if ($null -ne $lines -and $null -ne $lines.Value) {
                foreach ($l in @($lines.Value)) {
                    $e = $l.PSObject.Properties['entity']; $c = $l.PSObject.Properties['entityCategory']
                    if ($null -eq $e -or -not [string]$e.Value) { continue }
                    $cat = if ($null -ne $c -and $null -ne $c.Value) { [string]$c.Value } else { '' }
                    if (-not $map.ContainsKey([string]$e.Value) -or (-not $map[[string]$e.Value] -and $cat)) { $map[[string]$e.Value] = $cat }
                }
            }
        } catch { Write-Warn "Could not read '$file': $($_.Exception.Message)" }
    }
    if ($null -ne $Cache) { $Cache[$Template] = $map }
    return $map
}


function Get-DmfChangeListEntityTemplates {
    <#
    .SYNOPSIS  Templates either side's pull index lists for an entity (Difference side first, no duplicates).
    #>
    param([Parameter(Mandatory)]$Comparison, [Parameter(Mandatory)][string]$Entity)
    $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $list = [System.Collections.Generic.List[string]]::new()
    foreach ($side in $Comparison.Difference, $Comparison.Reference) {
        $index = $side.Index
        if ($null -eq $index -or $null -eq $index.entities -or -not $index.entities.ContainsKey($Entity)) { continue }
        $e = $index.entities[$Entity]
        $tpls = if ($e.Contains('templates')) { @($e['templates']) } else { @() }
        foreach ($t in $tpls) { $t = [string]$t; if ($t -and $seen.Add($t)) { $list.Add($t) } }
    }
    return $list.ToArray()
}


function Resolve-DmfEntityCategory {
    <#
    .SYNOPSIS
        An entity's category: the snapshot envelope's entityCategory (Difference
        side, then Reference), else the entityCategory of the entity's entry in
        a _pull.json, else template.json for the entity's templates.
    .PARAMETER Snapshots
        The entity's snapshot objects (Read-DmfEntitySnapshot output, $null allowed).
    .PARAMETER EnvelopeExtras
        Optional pre-read Read-DmfSnapshotEnvelopeExtras results in the same order.
    .PARAMETER IndexEntries
        Optional _pull.json entries for the entity (Read-DmfPullIndex hashtables, $null allowed).
    .OUTPUTS
        [pscustomobject]  Category ('' when unknown), Source ('snapshot' |
        'pull index' | 'template.json (<template>)' | 'none')
    #>
    param(
        [Parameter(Mandatory)][string]$Entity,
        [AllowEmptyCollection()][object[]]$Snapshots = @(),
        [AllowEmptyCollection()][object[]]$EnvelopeExtras,
        [AllowEmptyCollection()][object[]]$IndexEntries = @(),
        [AllowEmptyCollection()][string[]]$Templates = @(),
        [string]$ResourcesPath,
        [hashtable]$Cache
    )
    for ($i = 0; $i -lt @($Snapshots).Count; $i++) {
        $s = $Snapshots[$i]
        if ($null -eq $s) { continue }
        $x = if ($EnvelopeExtras -and $i -lt $EnvelopeExtras.Count -and $null -ne $EnvelopeExtras[$i]) { $EnvelopeExtras[$i] } else { Read-DmfSnapshotEnvelopeExtras -Path $s.Path }
        if ($x.EntityCategory) { return [pscustomobject]@{ Category = $x.EntityCategory; Source = 'snapshot' } }
    }
    foreach ($entry in @($IndexEntries)) {
        if ($null -eq $entry -or -not $entry.Contains('entityCategory')) { continue }
        $v = [string]$entry['entityCategory']
        if ($v) { return [pscustomobject]@{ Category = $v; Source = 'pull index' } }
    }
    if ($ResourcesPath -and (Test-Path -LiteralPath $ResourcesPath -PathType Container)) {
        foreach ($t in $Templates) {
            $map = Get-DmfChangeListTemplateCategories -ResourcesPath $ResourcesPath -Template $t -Cache $Cache
            if ($map.ContainsKey($Entity) -and $map[$Entity]) { return [pscustomobject]@{ Category = [string]$map[$Entity]; Source = "template.json ($t)" } }
        }
    }
    return [pscustomobject]@{ Category = ''; Source = 'none' }
}


function Get-DmfChangeListBucket {
    <#
    .SYNOPSIS
        Which change-list section an entity belongs to.
    .OUTPUTS
        [pscustomobject]  Bucket (Apply | Review | ListOnly | DoNotApply | CountOnly),
        Category (canonical case, or the raw value), CategoryKnown, Pattern (the
        -DoNotApply / -ListOnly pattern that matched, or $null)
    #>
    param(
        [Parameter(Mandatory)][string]$Entity,
        [AllowNull()][AllowEmptyString()][string]$Category,
        [AllowNull()][AllowEmptyCollection()][string[]]$ListOnly,
        [AllowNull()][AllowEmptyCollection()][string[]]$DoNotApply
    )
    $known = @('Parameters', 'Reference', 'Master', 'Document', 'Transaction')
    $canon = ''
    foreach ($k in $known) { if ($Category -and $Category.Trim() -eq $k) { $canon = $k; break } }   # -eq is case-insensitive
    $out = [pscustomobject]@{ Bucket = ''; Category = $(if ($canon) { $canon } elseif ($Category) { $Category.Trim() } else { '' }); CategoryKnown = [bool]$canon; Pattern = $null }

    $hit = Test-DmfChangeListPattern -Name $Entity -Patterns $DoNotApply
    if ($hit) { $out.Bucket = 'DoNotApply'; $out.Pattern = $hit; return $out }
    $hit = Test-DmfChangeListPattern -Name $Entity -Patterns $ListOnly
    if ($hit) { $out.Bucket = 'ListOnly'; $out.Pattern = $hit; return $out }

    if ($canon -eq 'Parameters' -or $canon -eq 'Reference') { $out.Bucket = 'Apply' }
    elseif ($canon -eq 'Document' -or $canon -eq 'Transaction') { $out.Bucket = 'CountOnly' }
    else { $out.Bucket = 'Review' }
    return $out
}


function Get-DmfChangeListSideInfo {
    <#
    .SYNOPSIS  Environment, URL, legal entity, pull time and templates of one comparison side.
    #>
    param([Parameter(Mandatory)]$Side)
    $idx = $Side.Index
    $lr  = if ($null -ne $idx) { $idx.lastRun } else { $null }
    [pscustomobject]@{
        Path        = $Side.Path
        Environment = $(if ($null -ne $idx -and $idx.environment) { [string]$idx.environment } else { Split-Path (Split-Path $Side.Path -Parent) -Leaf })
        Url         = $(if ($null -ne $idx -and $idx.environmentUrl) { [string]$idx.environmentUrl } else { '' })
        LegalEntity = $(if ($null -ne $idx -and $idx.legalEntity) { [string]$idx.legalEntity } else { Split-Path $Side.Path -Leaf })
        PulledAt    = $(if ($null -ne $lr -and $null -ne $lr.PSObject.Properties['finishedAt']) { [string]$lr.finishedAt } else { '' })
        Templates   = $(if ($null -ne $lr -and $null -ne $lr.PSObject.Properties['templates']) { @($lr.templates) -join ', ' } else { '' })
    }
}


function Get-DmfChangeListApplicationVersion {
    <#
    .SYNOPSIS
        The application version recorded for one side: _pull.json (top level,
        then lastRun), else the snapshot envelopes.  '' when not recorded.
    #>
    param([Parameter(Mandatory)][string]$Folder, [AllowEmptyCollection()][object[]]$EnvelopeExtras = @())
    $file = Join-Path $Folder '_pull.json'
    if (Test-Path -LiteralPath $file -PathType Leaf) {
        try {
            $raw = [System.IO.File]::ReadAllText((Convert-Path -LiteralPath $file), [System.Text.Encoding]::UTF8) | ConvertFrom-Json
            foreach ($obj in @($raw, $(if ($null -ne $raw.PSObject.Properties['lastRun']) { $raw.lastRun } else { $null }))) {
                if ($null -eq $obj) { continue }
                foreach ($n in $Script:DmfChangeListApplicationVersionNames) {
                    $p = $obj.PSObject.Properties[$n]
                    if ($null -ne $p -and $null -ne $p.Value -and [string]$p.Value) { return [string]$p.Value }
                }
            }
        } catch { }
    }
    $versions = @($EnvelopeExtras | Where-Object { $null -ne $_ -and $_.ApplicationVersion } | ForEach-Object { $_.ApplicationVersion } | Select-Object -Unique)
    return ($versions -join ', ')
}


function New-DmfChangeListRow {
    param($Template, $Entity, $ChangeType, $Key, $Field, $ReferenceValue, $DifferenceValue, $Record)
    [pscustomobject]@{
        Template        = $Template
        Entity          = $Entity
        ChangeType      = $ChangeType
        Action          = Get-DmfChangeListAction -ChangeType $ChangeType
        Key             = $Key          # record whose key fields identify the row
        Field           = $Field        # '' for a whole-record add / remove
        ReferenceValue  = $ReferenceValue
        DifferenceValue = $DifferenceValue
        Record          = $Record       # the whole record for Added / Removed
    }
}


function New-DmfChangeList {
    <#
    .SYNOPSIS
        Buckets every entity of a comparison for the change-list report.

    .PARAMETER Comparison
        Output of Compare-DmfSnapshotFolders.

    .PARAMETER ResourcesPath
        Folder holding <template>/template.json, used for the category when a
        snapshot does not carry one.

    .PARAMETER ListOnly / DoNotApply
        Entity-label wildcard patterns.  DoNotApply wins when both match.

    .OUTPUTS
        [pscustomobject]  Comparison, Entities[] (Entity, Status, Reason,
        Category, CategoryKnown, CategorySource, Bucket, Pattern, Templates,
        Template, Item, Result, Added, Removed, Changed, Rows[]),
        ApplicationVersion (Reference, Difference), ListOnly, DoNotApply
    #>
    param(
        [Parameter(Mandatory)]$Comparison,
        [string]$ResourcesPath,
        [AllowNull()][AllowEmptyCollection()][string[]]$ListOnly = @(),
        [AllowNull()][AllowEmptyCollection()][string[]]$DoNotApply = @()
    )
    $cache = @{}
    $refExtras  = [System.Collections.Generic.List[object]]::new()
    $diffExtras = [System.Collections.Generic.List[object]]::new()
    $filter = @(if ($Comparison.PSObject.Properties['TemplateFilter']) { @($Comparison.TemplateFilter) | Where-Object { $_ } })

    $entities = [System.Collections.Generic.List[object]]::new()
    foreach ($item in $Comparison.Entities) {
        $rx = if ($null -ne $item.Reference)  { Read-DmfSnapshotEnvelopeExtras -Path $item.Reference.Path }  else { $null }
        $dx = if ($null -ne $item.Difference) { Read-DmfSnapshotEnvelopeExtras -Path $item.Difference.Path } else { $null }
        if ($null -ne $rx) { $refExtras.Add($rx) }
        if ($null -ne $dx) { $diffExtras.Add($dx) }

        $templates = @(Get-DmfChangeListEntityTemplates -Comparison $Comparison -Entity $item.Entity)
        $entries = @(foreach ($side in $Comparison.Difference, $Comparison.Reference) {
            if ($null -ne $side.Index -and $null -ne $side.Index.entities -and $side.Index.entities.ContainsKey($item.Entity)) { $side.Index.entities[$item.Entity] }
        })
        $catArgs = @{ Entity = $item.Entity; Snapshots = @($item.Difference, $item.Reference); EnvelopeExtras = @($dx, $rx); IndexEntries = $entries; Templates = $templates; Cache = $cache }
        if ($ResourcesPath) { $catArgs['ResourcesPath'] = $ResourcesPath }
        $cat = Resolve-DmfEntityCategory @catArgs
        $b   = Get-DmfChangeListBucket -Entity $item.Entity -Category $cat.Category -ListOnly $ListOnly -DoNotApply $DoNotApply

        $primary = ''
        foreach ($t in $templates) { if (Test-DmfChangeListPattern -Name $t -Patterns $filter) { $primary = $t; break } }
        if (-not $primary -and $templates.Count -gt 0) { $primary = @($templates | Sort-Object)[0] }

        $r = $item.Result
        $rows = [System.Collections.Generic.List[object]]::new()
        if ($null -ne $r -and ($b.Bucket -eq 'Apply' -or $b.Bucket -eq 'Review')) {
            foreach ($rec in $r.Added)   { $rows.Add((New-DmfChangeListRow $primary $item.Entity 'Added'   $rec '' $null $null $rec)) }
            foreach ($c in $r.Changed) {
                foreach ($fc in $c.Fields) { $rows.Add((New-DmfChangeListRow $primary $item.Entity 'Changed' $c.Reference $fc.Field $fc.ReferenceValue $fc.DifferenceValue $null)) }
            }
            foreach ($rec in $r.Removed) { $rows.Add((New-DmfChangeListRow $primary $item.Entity 'Removed' $rec '' $null $null $rec)) }
        }

        $entities.Add([pscustomobject]@{
            Entity         = $item.Entity
            Status         = $item.Status
            Reason         = $item.Reason
            Category       = $b.Category
            CategoryKnown  = $b.CategoryKnown
            CategorySource = $cat.Source
            Bucket         = $b.Bucket
            Pattern        = $b.Pattern
            Templates      = $templates
            Template       = $primary
            Item           = $item
            Result         = $r
            Added          = $(if ($null -ne $r) { @($r.Added).Count } else { 0 })
            Removed        = $(if ($null -ne $r) { @($r.Removed).Count } else { 0 })
            Changed        = $(if ($null -ne $r) { @($r.Changed).Count } else { 0 })
            Rows           = $rows.ToArray()
        })
    }

    return [pscustomobject]@{
        Comparison         = $Comparison
        Entities           = $entities.ToArray()
        ListOnly           = @($ListOnly)
        DoNotApply         = @($DoNotApply)
        ApplicationVersion = [pscustomobject]@{
            Reference  = Get-DmfChangeListApplicationVersion -Folder $Comparison.Reference.Path  -EnvelopeExtras $refExtras.ToArray()
            Difference = Get-DmfChangeListApplicationVersion -Folder $Comparison.Difference.Path -EnvelopeExtras $diffExtras.ToArray()
        }
    }
}


function Get-DmfChangeListListedRecords {
    <#
    .SYNOPSIS
        For a -ListOnly entity: one row per record key with the side(s) it exists on.
    .OUTPUTS
        Objects: Record, KeyFields, InReference, InDifference, Differs
    #>
    param([Parameter(Mandatory)]$Entry, [AllowEmptyCollection()][string[]]$IgnorePatterns = @())
    $item = $Entry.Item; $r = $Entry.Result
    $refRecs  = @(if ($null -ne $item.Reference)  { $item.Reference.Records })
    $diffRecs = @(if ($null -ne $item.Difference) { $item.Difference.Records })
    $keyFields = @()
    if ($null -ne $r) { $keyFields = @($r.KeyFields) }
    else {
        $snap = if ($null -ne $item.Difference) { $item.Difference } else { $item.Reference }
        $keyFields = @($snap.KeyFields | Where-Object { $_ -and -not (Test-DmfIgnoredField -Name $_ -Patterns $IgnorePatterns) })
        if ($keyFields.Count -eq 0) { $keyFields = @(Get-DmfRecordFieldNames -Records @($refRecs + $diffRecs) | Where-Object { -not (Test-DmfIgnoredField -Name $_ -Patterns $IgnorePatterns) }) }
    }
    $changedKeys = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    if ($null -ne $r) { foreach ($c in $r.Changed) { [void]$changedKeys.Add($c.Key) } }

    $rows  = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $order = [System.Collections.Generic.List[string]]::new()
    foreach ($pair in @(@{ Recs = $refRecs; Side = 'InReference' }, @{ Recs = $diffRecs; Side = 'InDifference' })) {
        foreach ($rec in $pair.Recs) {
            $k = Get-DmfCompareKey -Record $rec -KeyFields $keyFields
            if (-not $rows.ContainsKey($k)) {
                $rows[$k] = [pscustomobject]@{ Record = $rec; KeyFields = $keyFields; InReference = $false; InDifference = $false; Differs = $changedKeys.Contains($k) }
                $order.Add($k)
            }
            $rows[$k].($pair.Side) = $true
        }
    }
    foreach ($k in ($order | Sort-Object)) { $rows[$k] }
}


# =============================================================================
#  HTML
# =============================================================================

function Format-DmfChangeListValueHtml {
    <#
    .SYNOPSIS  One value as HTML: masked when the field matches, '(null)' muted, encoded.
    #>
    param([AllowNull()][AllowEmptyString()][string]$Field, [AllowNull()]$Value, [AllowEmptyCollection()][string[]]$MaskPatterns = @())
    if ($null -eq $Value) { return '<span class="kv">(null)</span>' }
    $masked = [bool](Test-DmfChangeListPattern -Name $Field -Patterns $MaskPatterns)
    $text = if ($masked) { ConvertTo-DmfMaskedValue -Value $Value } else { ConvertTo-DmfChangeListText -Value $Value }
    if ($null -eq $text) { return '<span class="kv">(null)</span>' }
    $enc = ConvertTo-HtmlEncoded $text
    if ($masked) { return "<span class=""cl-masked"">$enc</span>" }
    return $enc
}


function Format-DmfChangeListFieldsHtml {
    <#
    .SYNOPSIS  'Field=value; ...' for the named fields of a record (masked, encoded).
    #>
    param($Record, [AllowEmptyCollection()][string[]]$Fields = @(), [AllowEmptyCollection()][string[]]$MaskPatterns = @(), [int]$Max = 0)
    if ($null -eq $Record) { return '' }
    $parts = [System.Collections.Generic.List[string]]::new()
    $n = 0
    foreach ($f in $Fields) {
        if ($Max -gt 0 -and $n -ge $Max) { $parts.Add('&hellip;'); break }
        $p = $Record.PSObject.Properties[$f]
        $v = if ($null -ne $p) { $p.Value } else { $null }
        $parts.Add("<b>$(ConvertTo-HtmlEncoded $f)</b>=$(Format-DmfChangeListValueHtml -Field $f -Value $v -MaskPatterns $MaskPatterns)")
        $n++
    }
    return "<span class=""kv"">$($parts -join '; ')</span>"
}


function Get-DmfChangeListFilterScript {
    <# .SYNOPSIS  The client-side filter: the Analysis report's, plus hiding template groups left empty. #>
    return @'
function dmfFilter(q){q=(q||'').toLowerCase();var n=0,shown=0;document.querySelectorAll('details.entity').forEach(function(d){n++;var hit=!q||d.textContent.toLowerCase().indexOf(q)>=0;d.style.display=hit?'':'none';if(hit){shown++;if(q){d.open=true;d.querySelectorAll('tbody tr').forEach(function(tr){tr.style.display=tr.textContent.toLowerCase().indexOf(q)>=0||d.getAttribute('data-entity').toLowerCase().indexOf(q)>=0||(d.getAttribute('data-template')||'').toLowerCase().indexOf(q)>=0?'':'none';});}else{d.querySelectorAll('tbody tr').forEach(function(tr){tr.style.display='';});}}});document.querySelectorAll('.cl-group').forEach(function(g){var any=false;g.querySelectorAll('details.entity').forEach(function(d){if(d.style.display!=='none'){any=true;}});g.style.display=any?'':'none';});var i=document.getElementById('fltinfo');if(i){i.textContent=q?(shown+' of '+n+' entities match'):'';}}
'@
}


function ConvertTo-DmfChangeListHtml {
    <#
    .SYNOPSIS
        Renders a change list (New-DmfChangeList) as a self-contained HTML page.

    .PARAMETER ReferenceInfo / DifferenceInfo
        Get-DmfChangeListSideInfo output (or the script's equivalent).

    .PARAMETER MaskPatterns
        Field-name wildcards whose values are masked everywhere on the page, or
        '<entity wildcard>::<field wildcard>' to mask a field in matching
        entities only (see Resolve-DmfChangeListMaskPatterns).

    .PARAMETER MaxRowsPerEntity
        Rows rendered per entity; the rest are counted in a note.
    #>
    param(
        [Parameter(Mandatory)]$ChangeList,
        [Parameter(Mandatory)]$ReferenceInfo,
        [Parameter(Mandatory)]$DifferenceInfo,
        [AllowEmptyCollection()][string[]]$MaskPatterns = @(),
        [ValidateRange(1, 100000)][int]$MaxRowsPerEntity = 500,
        [switch]$Strict,
        [string]$Generated = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
    )
    $h = { param($t) ConvertTo-HtmlEncoded ([string]$t) }
    $cmp = $ChangeList.Comparison
    $ignore = @($cmp.IgnorePatterns)
    # An entity pulled on neither side has nothing to apply, review or list; it
    # appears only under "What this run could not see".
    $notPulled = @($ChangeList.Entities | Where-Object { $_.Status -eq 'NotPulled' })
    $all = @($ChangeList.Entities | Where-Object { $_.Status -ne 'NotPulled' })
    $compared = @($all | Where-Object { $_.Status -eq 'Compared' })
    $hasDelta = { param($e) ($e.Added + $e.Removed + $e.Changed) -gt 0 }
    # Field patterns for the entity being rendered; reset per entity below.
    $entityMask = Resolve-DmfChangeListMaskPatterns -Entity '' -Patterns $MaskPatterns

    $byBucket = @{}
    foreach ($name in 'Apply', 'Review', 'ListOnly', 'DoNotApply', 'CountOnly') { $byBucket[$name] = @($all | Where-Object { $_.Bucket -eq $name }) }

    $keyHtml = {
        param($rec, $keyFields, $maxFields)
        Format-DmfChangeListFieldsHtml -Record $rec -Fields $keyFields -MaskPatterns $entityMask -Max $maxFields
    }
    $recordHtml = {
        param($rec, $keyFields)
        $fields = @(foreach ($p in $rec.PSObject.Properties) { if ($keyFields -contains $p.Name) { continue }; if (Test-DmfIgnoredField -Name $p.Name -Patterns $ignore) { continue }; $p.Name })
        if ($fields.Count -eq 0) { return '<span class="kv">(key fields only)</span>' }
        Format-DmfChangeListFieldsHtml -Record $rec -Fields $fields -MaskPatterns $entityMask
    }
    $rowsTable = {
        param($entry, [bool]$withTemplate)
        $entityMask = Resolve-DmfChangeListMaskPatterns -Entity $entry.Entity -Patterns $MaskPatterns
        $r = $entry.Result
        $sb = [System.Text.StringBuilder]::new()
        $cols = if ($withTemplate) { '<th>Template</th>' } else { '' }
        [void]$sb.AppendLine("<div class=""table-wrap""><table><thead><tr>$cols<th>Entity</th><th>Record key</th><th>Field</th><th>Reference value (folder 1)</th><th>Difference value (folder 2)</th><th>Action</th></tr></thead><tbody>")
        $rendered = 0
        foreach ($row in $entry.Rows) {
            if ($rendered -ge $MaxRowsPerEntity) { break }
            $cls = if ($row.ChangeType -eq 'Added') { 'k-add' } elseif ($row.ChangeType -eq 'Removed') { 'k-rem' } else { 'k-chg' }
            $badge = if ($row.ChangeType -eq 'Added') { 'b-add' } elseif ($row.ChangeType -eq 'Removed') { 'b-rem' } else { 'b-chg' }
            $field = if ($row.Field) { "<span class=""mono"">$(& $h $row.Field)</span>" } else { '<span class="kv">(whole record)</span>' }
            if ($row.ChangeType -eq 'Changed') {
                $rv = "<span class=""diff-old"">$(Format-DmfChangeListValueHtml -Field $row.Field -Value $row.ReferenceValue -MaskPatterns $entityMask)</span>"
                $dv = "<span class=""diff-new"">$(Format-DmfChangeListValueHtml -Field $row.Field -Value $row.DifferenceValue -MaskPatterns $entityMask)</span>"
            } elseif ($row.ChangeType -eq 'Added') {
                $rv = '<span class="kv">(missing)</span>'
                $dv = & $recordHtml $row.Record $r.KeyFields
            } else {
                $rv = & $recordHtml $row.Record $r.KeyFields
                $dv = '<span class="kv">(missing)</span>'
            }
            $tcell = if ($withTemplate) { "<td>$(& $h $row.Template)</td>" } else { '' }
            [void]$sb.AppendLine("<tr class=""$cls"">$tcell<td>$(& $h $row.Entity)</td><td>$(& $keyHtml $row.Key $r.KeyFields 0)</td><td>$field</td><td>$rv</td><td>$dv</td><td><span class=""badge $badge"">$(& $h $row.Action)</span></td></tr>")
            $rendered++
        }
        [void]$sb.AppendLine('</tbody></table></div>')
        $total = @($entry.Rows).Count
        if ($total -gt $rendered) { [void]$sb.AppendLine("<div class=""more"">&hellip; $($total - $rendered) more row(s) not shown (-MaxRowsPerEntity $MaxRowsPerEntity); use -PassThru or -JsonPath for the full set.</div>") }
        return $sb.ToString()
    }
    $entityNote = {
        param($e)
        $notes = @()
        $r = $e.Result
        if ($null -ne $r) {
            if ($r.Keyless) { $notes += 'keyless: every common field is the key, so changes show as remove + add' }
            if ($null -ne $r.PSObject.Properties['SingleRecord'] -and $r.SingleRecord) { $notes += 'one record per company: compared field by field' }
            $coll = @($r.KeyCollisions.Reference).Count + @($r.KeyCollisions.Difference).Count
            if ($coll -gt 0) { $notes += "$coll duplicate key(s): a changed record with such a key shows as remove + add" }
        }
        if ($e.Item.StaleReference -or $e.Item.StaleDifference) { $notes += 'out-of-date file: the last pull of this entity failed' }
        if ($e.Item.Truncated) { $notes += 'truncated pull: list incomplete' }
        if (@($e.Templates).Count -gt 1) { $notes += "also in: $((@($e.Templates | Where-Object { $_ -ne $e.Template })) -join ', ')" }
        return $notes
    }

    # ---------------------------------------------------------------- header
    $side = {
        param($label, $info, $ver)
        $verText = if ($ver) { & $h $ver } else { 'not recorded' }
        "<div class=""side""><b>$label</b>$(& $h $info.Environment) / $(& $h $info.LegalEntity)<br>$(& $h $info.Url)<br>pulled $(& $h $info.PulledAt)$(if ($info.Templates) { " &bull; $(& $h $info.Templates)" })<br>application version: $verText<br><span class=""mono"">$(& $h $info.Path)</span></div>"
    }
    $header = @"
<header class="page-header">
  <h1>D365 F&amp;O &mdash; Configuration change list</h1>
  <div class="meta"><span>Generated: $(& $h $Generated)</span><span>Ignored fields: $(& $h ($ignore -join ', '))</span><span>Masked fields: $(if (@($MaskPatterns).Count) { & $h (@($MaskPatterns) -join ', ') } else { 'none' })</span>$(if ($Strict) { '<span>&#9888; Strict values</span>' })</div>
  <div class="sides">
    $(& $side 'Reference &mdash; environment to change (folder 1)' $ReferenceInfo $ChangeList.ApplicationVersion.Reference)
    $(& $side 'Difference &mdash; source of truth (folder 2)' $DifferenceInfo $ChangeList.ApplicationVersion.Difference)
  </div>
</header>
"@

    $body = [System.Text.StringBuilder]::new()
    [void]$body.AppendLine('<div class="notice info cl-direction">Folder 1 (<b>reference</b>) is the environment to change; folder 2 (<b>difference</b>) is the source of truth.  &ldquo;Add to reference&rdquo; means the record exists in folder 2 and is missing from folder 1.</div>')

    # ---------------------------------------------------------------- 1. summary
    [void]$body.AppendLine('<section class="section cl-section" id="cl-summary"><h2>1. Summary</h2></section>')

    # A side with no records has no field list, so every field of the other side
    # looks like drift; that is an empty entity, not a schema difference.
    $drift = @($compared | Where-Object {
        @($_.Result.SchemaDrift.ReferenceOnly).Count + @($_.Result.SchemaDrift.DifferenceOnly).Count -gt 0 -and
        @($_.Item.Reference.Fields).Count -gt 0 -and @($_.Item.Difference.Fields).Count -gt 0
    })
    if ($drift.Count -gt 0) {
        [void]$body.AppendLine("<div class=""notice cl-drift""><b>&#9888; Schema drift in $($drift.Count) entity(ies).</b>  These fields exist on one side only, so they were not compared and are not in the work list.  Usually the two environments run different application versions or have different extensions; resolve before applying.</div>")
        [void]$body.AppendLine('<div class="section"><div class="table-wrap"><table class="cl-drift-table"><thead><tr><th>Entity</th><th>Only in reference (folder 1)</th><th>Only in difference (folder 2)</th></tr></thead><tbody>')
        foreach ($e in $drift) {
            [void]$body.AppendLine("<tr class=""r-warn""><td>$(& $h $e.Entity)</td><td class=""mono"">$(& $h (@($e.Result.SchemaDrift.ReferenceOnly) -join ', '))</td><td class=""mono"">$(& $h (@($e.Result.SchemaDrift.DifferenceOnly) -join ', '))</td></tr>")
        }
        [void]$body.AppendLine('</tbody></table></div></div>')
    }

    $applyRows = 0; foreach ($e in $byBucket['Apply']) { $applyRows += @($e.Rows).Count }
    $reviewRows = 0; foreach ($e in $byBucket['Review']) { $reviewRows += @($e.Rows).Count }
    [void]$body.AppendLine('<section class="summary">')
    [void]$body.AppendLine("  <div class='card chg'><div class='val'>$applyRows</div><div class='lbl'>Rows to apply</div></div>")
    [void]$body.AppendLine("  <div class='card warn'><div class='val'>$reviewRows</div><div class='lbl'>Rows to review</div></div>")
    [void]$body.AppendLine("  <div class='card'><div class='val'>$(@($byBucket['ListOnly']).Count)</div><div class='lbl'>Listed entities</div></div>")
    [void]$body.AppendLine("  <div class='card err'><div class='val'>$(@($byBucket['DoNotApply']).Count)</div><div class='lbl'>Do not apply</div></div>")
    [void]$body.AppendLine("  <div class='card $(if ($drift.Count) { 'warn' })'><div class='val'>$($drift.Count)</div><div class='lbl'>Schema drift</div></div>")
    [void]$body.AppendLine('</section>')

    # counts per bucket
    $bucketLabels = [ordered]@{ Apply = '2. Apply (Parameters, Reference)'; Review = '3. Review (Master, category unknown)'; ListOnly = '4. Listed, not compared'; DoNotApply = '5. Do not apply'; Document = 'Document (counts only)'; Transaction = 'Transaction (counts only)' }
    [void]$body.AppendLine('<div class="section"><h3 class="cl-h3">Counts per section</h3><div class="table-wrap"><table class="cl-buckets"><thead><tr><th>Section</th><th class="r">Entities compared</th><th class="r">With differences</th><th class="r">Add to reference</th><th class="r">Remove from reference</th><th class="r">Change in reference</th><th class="r">One side only</th></tr></thead><tbody>')
    foreach ($k in $bucketLabels.Keys) {
        $set = @(if ($k -eq 'Document' -or $k -eq 'Transaction') { $byBucket['CountOnly'] | Where-Object { $_.Category -eq $k } } else { $byBucket[$k] })
        $cmpSet = @($set | Where-Object { $_.Status -eq 'Compared' })
        $a = 0; $rm = 0; $c = 0; $wd = 0
        foreach ($e in $cmpSet) { $a += $e.Added; $rm += $e.Removed; $c += $e.Changed; if (& $hasDelta $e) { $wd++ } }
        [void]$body.AppendLine("<tr data-bucket=""$k""><td>$(& $h $bucketLabels[$k])</td><td class=""r"">$($cmpSet.Count)</td><td class=""r"">$wd</td><td class=""r"">$a</td><td class=""r"">$rm</td><td class=""r"">$c</td><td class=""r"">$($set.Count - $cmpSet.Count)</td></tr>")
    }
    [void]$body.AppendLine('</tbody></table></div><div class="sub">Rows to apply and review count one row per field for changes and one row per record for additions and removals; the table counts records.</div></div>')

    # what the run could not see
    $oneSide   = @($all | Where-Object { $_.Status -ne 'Compared' })
    $keyless   = @($compared | Where-Object { $_.Result.Keyless })
    $colliding = @($compared | Where-Object { @($_.Result.KeyCollisions.Reference).Count + @($_.Result.KeyCollisions.Difference).Count -gt 0 })
    $stale     = @($all | Where-Object { $_.Item.StaleReference -or $_.Item.StaleDifference })
    $truncated = @($compared | Where-Object { $_.Item.Truncated })
    $tplOneSide = @(@($cmp.Templates) | Where-Object { $null -ne $_ -and (-not $_.InReferenceIndex -or -not $_.InDifferenceIndex) })
    [void]$body.AppendLine('<div class="section cl-blind"><h3 class="cl-h3">What this run could not see</h3>')
    if (($oneSide.Count + $notPulled.Count + $stale.Count + $keyless.Count + $colliding.Count + $truncated.Count + $tplOneSide.Count) -eq 0) {
        [void]$body.AppendLine('<div class="sub">Nothing: every entity was pulled on both sides, keyed, complete and without duplicate keys.</div>')
    } else {
        [void]$body.AppendLine('<div class="table-wrap"><table><thead><tr><th>Issue</th><th>Entity / template</th><th>Detail</th></tr></thead><tbody>')
        foreach ($e in $oneSide) {
            $where = if ($e.Status -eq 'OnlyInReference') { 'only in reference (folder 1)' } else { 'only in difference (folder 2)' }
            [void]$body.AppendLine("<tr class=""r-err cl-oneside""><td>Entity on one side only</td><td>$(& $h $e.Entity)</td><td>$where; other side: $(& $h $e.Reason)</td></tr>")
        }
        foreach ($e in $notPulled) {
            $cls = if ($e.Item.Expected) { 'r-mute' } else { 'r-err' }
            [void]$body.AppendLine("<tr class=""$cls cl-notpulled""><td>Entity not pulled on either side</td><td>$(& $h $e.Entity)</td><td>$(& $h $e.Reason)</td></tr>")
        }
        foreach ($e in $stale) {
            $detail = @(if ($e.Item.StaleReference)  { "reference (folder 1): $($e.Item.StaleReference)" }
                        if ($e.Item.StaleDifference) { "difference (folder 2): $($e.Item.StaleDifference)" }) -join '; '
            [void]$body.AppendLine("<tr class=""r-err cl-stale""><td>Out-of-date file</td><td>$(& $h $e.Entity)</td><td>$(& $h $detail)</td></tr>")
        }
        foreach ($e in $keyless) {
            [void]$body.AppendLine("<tr class=""r-warn cl-keyless""><td>Keyless entity</td><td>$(& $h $e.Entity)</td><td>no key fields: every common field is the key, so a changed record shows as one removal and one addition</td></tr>")
        }
        foreach ($e in $colliding) {
            [void]$body.AppendLine("<tr class=""r-warn cl-collision""><td>Key collisions</td><td>$(& $h $e.Entity)</td><td>$(@($e.Result.KeyCollisions.Reference).Count) duplicate key(s) in reference, $(@($e.Result.KeyCollisions.Difference).Count) in difference; a changed record with such a key shows as one removal and one addition (give a unique key with -KeyOverride to see field changes)</td></tr>")
        }
        foreach ($e in $truncated) {
            [void]$body.AppendLine("<tr class=""r-warn cl-truncated""><td>Truncated pull</td><td>$(& $h $e.Entity)</td><td>a side stopped at -MaxRecordsPerEntity; records beyond it are invisible here</td></tr>")
        }
        foreach ($t in $tplOneSide) {
            $where = if (-not $t.InReferenceIndex) { 'pulled only in difference (folder 2)' } else { 'pulled only in reference (folder 1)' }
            [void]$body.AppendLine("<tr class=""r-warn cl-template-oneside""><td>Template on one side only</td><td>$(& $h $t.Template)</td><td>$where</td></tr>")
        }
        [void]$body.AppendLine('</tbody></table></div>')
    }
    [void]$body.AppendLine('</div>')

    # Document / Transaction counts
    $countOnly = @($byBucket['CountOnly'])
    if ($countOnly.Count -gt 0) {
        [void]$body.AppendLine('<div class="section cl-countonly"><h3 class="cl-h3">Document and Transaction entities (counts only)</h3><div class="sub">Not configuration: shown so the totals add up, not for applying.</div><div class="table-wrap"><table><thead><tr><th>Entity</th><th>Category</th><th class="r">Only in folder 2</th><th class="r">Only in folder 1</th><th class="r">Changed</th></tr></thead><tbody>')
        foreach ($e in ($countOnly | Sort-Object Category, Entity)) {
            $cells = if ($e.Status -eq 'Compared') { "<td class=""r"">$($e.Added)</td><td class=""r"">$($e.Removed)</td><td class=""r"">$($e.Changed)</td>" } else { '<td class="r">-</td><td class="r">-</td><td class="r">-</td>' }
            [void]$body.AppendLine("<tr><td>$(& $h $e.Entity)</td><td>$(& $h $e.Category)</td>$cells</tr>")
        }
        [void]$body.AppendLine('</tbody></table></div></div>')
    }

    [void]$body.AppendLine('<div class="toolbar"><label for="flt">Filter</label><input id="flt" type="search" placeholder="template, entity, key, field or value&hellip;" oninput="dmfFilter(this.value)"><span id="fltinfo" class="kv"></span></div>')

    # ---------------------------------------------------------------- 2. apply
    $apply = @($byBucket['Apply'] | Where-Object { $_.Status -eq 'Compared' -and @($_.Rows).Count -gt 0 })
    [void]$body.AppendLine('<section class="section cl-section" id="cl-apply"><h2>2. Apply</h2><div class="sub">Configuration entities (category Parameters or Reference).  One row per difference; make each change in the reference environment (folder 1).  Grouped by template, then entity.</div></section>')
    if ($apply.Count -eq 0) {
        [void]$body.AppendLine('<div class="section"><div class="sub">Nothing to apply.</div></div>')
    } else {
        $groups = $apply | Group-Object -Property { if ($_.Template) { $_.Template } else { '(no template)' } } | Sort-Object @{ Expression = { $_.Name -eq '(no template)' } }, Name
        foreach ($g in $groups) {
            $n = 0; foreach ($e in $g.Group) { $n += @($e.Rows).Count }
            [void]$body.AppendLine("<div class=""cl-group"" data-template=""$(& $h $g.Name)""><h3 class=""cl-template"">$(& $h $g.Name) <span class=""counts"">$n row(s)</span></h3>")
            foreach ($e in ($g.Group | Sort-Object Entity)) {
                $notes = & $entityNote $e
                $counts = "<span class='diff-new'>+$($e.Added)</span> / <span class='diff-old'>-$($e.Removed)</span> / ~$($e.Changed) &bull; $(& $h $e.Category)$(if (@($notes).Count) { ' &bull; ' + (& $h ($notes -join '; ')) })"
                [void]$body.AppendLine("<details class=""entity"" open data-entity=""$(& $h $e.Entity)"" data-template=""$(& $h $g.Name)""><summary><span class=""badge b-chg"">apply</span><span class=""name"">$(& $h $e.Entity)</span><span class=""counts"">$counts</span></summary><div class=""body"">")
                [void]$body.AppendLine((& $rowsTable $e $true))
                [void]$body.AppendLine('</div></details>')
            }
            [void]$body.AppendLine('</div>')
        }
    }

    # ---------------------------------------------------------------- 3. review
    $review = @($byBucket['Review'] | Where-Object { $_.Status -eq 'Compared' -and @($_.Rows).Count -gt 0 })
    [void]$body.AppendLine('<section class="section cl-section" id="cl-review"><h2>3. Review</h2><div class="sub">Master data, and entities whose category is unknown.  Decide per entity whether these belong in the reference environment; open an entity for its rows.</div></section>')
    if ($review.Count -eq 0) {
        [void]$body.AppendLine('<div class="section"><div class="sub">Nothing to review.</div></div>')
    } else {
        foreach ($e in ($review | Sort-Object @{ Expression = { $_.CategoryKnown } ; Descending = $true }, Entity)) {
            $notes = & $entityNote $e
            $catBadge = if ($e.CategoryKnown) { "<span class=""badge b-warn"">$(& $h $e.Category)</span>" } else { "<span class=""badge b-none cl-unknown"">Category unknown$(if ($e.Category) { ' (' + (& $h $e.Category) + ')' })</span>" }
            $counts = "added $($e.Added) &bull; removed $($e.Removed) &bull; changed $($e.Changed)$(if (@($notes).Count) { ' &bull; ' + (& $h ($notes -join '; ')) })"
            [void]$body.AppendLine("<details class=""entity"" data-entity=""$(& $h $e.Entity)"" data-template=""$(& $h $e.Template)""><summary>$catBadge<span class=""name"">$(& $h $e.Entity)</span><span class=""counts"">$counts</span></summary><div class=""body"">")
            [void]$body.AppendLine((& $rowsTable $e $true))
            [void]$body.AppendLine('</div></details>')
        }
    }

    # ---------------------------------------------------------------- 4. listed
    $listed = @($byBucket['ListOnly'])
    [void]$body.AppendLine("<section class=""section cl-section"" id=""cl-listed""><h2>4. Listed, not compared</h2><div class=""sub"">Entities matching -ListOnly ($(if (@($ChangeList.ListOnly).Count) { & $h (@($ChangeList.ListOnly) -join ', ') } else { 'none given' })).  Take each of these as a whole from the difference side (folder 2); field-level differences are not shown.</div></section>")
    if ($listed.Count -eq 0) {
        [void]$body.AppendLine('<div class="section"><div class="sub">No entities listed.</div></div>')
    } else {
        foreach ($e in ($listed | Sort-Object Entity)) {
            $entityMask = Resolve-DmfChangeListMaskPatterns -Entity $e.Entity -Patterns $MaskPatterns
            $recs = @(Get-DmfChangeListListedRecords -Entry $e -IgnorePatterns $ignore)
            $inRef = @($recs | Where-Object { $_.InReference }).Count
            $inDiff = @($recs | Where-Object { $_.InDifference }).Count
            $sideNote = if ($e.Status -eq 'OnlyInReference') { ' &bull; not pulled in folder 2: ' + (& $h $e.Reason) } elseif ($e.Status -eq 'OnlyInDifference') { ' &bull; not pulled in folder 1: ' + (& $h $e.Reason) } else { '' }
            $keyless = ($null -ne $e.Result -and $e.Result.Keyless)
            [void]$body.AppendLine("<details class=""entity"" data-entity=""$(& $h $e.Entity)"" data-template=""$(& $h $e.Template)""><summary><span class=""badge b-none"">take whole</span><span class=""name"">$(& $h $e.Entity)</span><span class=""counts"">$inRef record(s) in folder 1 &bull; $inDiff in folder 2$sideNote</span></summary><div class=""body"">")
            [void]$body.AppendLine("<div class=""notice info"" style=""margin:8px 14px"">Take <b>$(& $h $e.Entity)</b> as a whole from the difference side (folder 2).$(if ($keyless) { '  Keyless: records are shown by their first fields.' })</div>")
            [void]$body.AppendLine('<div class="table-wrap"><table><thead><tr><th>Record</th><th>In reference (folder 1)</th><th>In difference (folder 2)</th></tr></thead><tbody>')
            $rendered = 0
            foreach ($x in $recs) {
                if ($rendered -ge $MaxRowsPerEntity) { break }
                $cls = if ($x.InReference -and $x.InDifference) { if ($x.Differs) { 'k-chg' } else { '' } } elseif ($x.InDifference) { 'k-add' } else { 'k-rem' }
                $both = if ($x.InReference -and $x.InDifference) { if ($x.Differs) { ' (differs)' } else { '' } } else { '' }
                [void]$body.AppendLine("<tr class=""$cls""><td>$(& $keyHtml $x.Record $x.KeyFields $(if ($keyless) { 4 } else { 0 }))</td><td>$(if ($x.InReference) { 'yes' + $both } else { '&mdash;' })</td><td>$(if ($x.InDifference) { 'yes' + $both } else { '&mdash;' })</td></tr>")
                $rendered++
            }
            [void]$body.AppendLine('</tbody></table></div>')
            if ($recs.Count -gt $rendered) { [void]$body.AppendLine("<div class=""more"">&hellip; $($recs.Count - $rendered) more record(s) not shown (-MaxRowsPerEntity $MaxRowsPerEntity).</div>") }
            [void]$body.AppendLine('</div></details>')
        }
    }

    # ---------------------------------------------------------------- 5. do not apply
    $dna = @($byBucket['DoNotApply'])
    [void]$body.AppendLine('<section class="section cl-section" id="cl-donotapply"><h2>5. Do not apply</h2><div class="sub">Environment-specific entities (users, security assignments, batch jobs, server settings and anything matching -DoNotApply).  Their differences are expected; they are listed only so nobody applies them.</div></section>')
    if ($dna.Count -eq 0) {
        [void]$body.AppendLine('<div class="section"><div class="sub">None in this comparison.</div></div>')
    } else {
        [void]$body.AppendLine('<div class="section"><div class="table-wrap"><table class="cl-dna"><thead><tr><th>Entity</th><th>Matched</th><th class="r">Only in folder 2</th><th class="r">Only in folder 1</th><th class="r">Changed</th><th>Note</th></tr></thead><tbody>')
        foreach ($e in ($dna | Sort-Object Entity)) {
            $cells = if ($e.Status -eq 'Compared') { "<td class=""r"">$($e.Added)</td><td class=""r"">$($e.Removed)</td><td class=""r"">$($e.Changed)</td><td>do not apply</td>" } else { "<td class=""r"">-</td><td class=""r"">-</td><td class=""r"">-</td><td>one side only: $(& $h $e.Reason)</td>" }
            [void]$body.AppendLine("<tr class=""r-mute""><td>$(& $h $e.Entity)</td><td class=""mono"">$(& $h $e.Pattern)</td>$cells</tr>")
        }
        [void]$body.AppendLine('</tbody></table></div></div>')
    }

    $footer = "D365 F&amp;O Configuration change list &nbsp;&bull;&nbsp; EnvironmentDataLoader / Compare-EnvironmentData.ps1 -ReportStyle ChangeList &nbsp;&bull;&nbsp; $(& $h $Generated)"
    $title  = "Change list: $($ReferenceInfo.Environment)/$($ReferenceInfo.LegalEntity) from $($DifferenceInfo.Environment)/$($DifferenceInfo.LegalEntity)"
    return (New-DmfHtmlDocument -Title $title -HeaderHtml $header -BodyHtml $body.ToString() -FooterHtml $footer -ExtraCss (Get-DmfChangeListCss) -ScriptJs (Get-DmfChangeListFilterScript))
}
