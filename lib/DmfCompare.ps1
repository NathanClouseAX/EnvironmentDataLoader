<#
.SYNOPSIS
    Comparison engine for OData snapshot folders (data/<env>/<LE>/) -- pure
    functions so the algorithm is unit-testable without files or a network.

.DESCRIPTION
    Dot-source this file (after DmfOutput.ps1, DmfTemplate.ps1 and DmfPull.ps1)
    to import:

        Get-DmfCompareDefaultIgnores   -- the default ignored-field patterns
        Test-DmfIgnoredField           -- wildcard match against the patterns
        ConvertTo-DmfComparableValue   -- value normalisation (numbers, dates, booleans, blanks)
        Get-DmfCompareKey              -- composite key string for a record
        Resolve-DmfDuplicateKeyRecords -- matches records that share one key
        Compare-DmfEntityRecords       -- Added / Removed / Changed / drift for two record sets
        Compare-DmfSnapshotFolders     -- the same for every entity in two folders
        ConvertTo-DmfCompareFindings   -- flat, CSV-friendly finding objects

    Terminology follows Compare-Object: Reference is the baseline, Difference
    the side under examination.  Added = only in Difference; Removed = only in
    Reference.

    Algorithm
    ─────────
      1. Entities present on one side only are reported with the reason from
         that side's _pull.json (not OData-enabled, failed, not in scope).
         An entity that either _pull.json lists but neither folder has data
         for is reported as NotPulled, with both reasons.
      2. Records are keyed by the entity's OData key fields minus any ignored
         field; with no key left, every common non-ignored field forms the key
         and only Added / Removed can be detected.  Duplicate keys are reported,
         and every record that shares a key is still compared: equal records
         are matched, and the others are Added or Removed, never Changed,
         because the key does not say which of them belong together.  The
         order of the records does not matter.
      3. Records present on both sides are compared field by field over the
         fields both sides have; a field on one side only is schema drift,
         reported once per entity.  Values are normalised unless -Strict.
#>

$Script:DmfCompareDefaultIgnores = @(
    '@odata.etag',
    'CreatedDateTime', 'CreatedBy', 'CreatedTransactionId',
    'ModifiedDateTime', 'ModifiedBy', 'ModifiedTransactionId',
    'RecId', 'RecVersion', 'Partition', '*RecId'
)
$Script:DmfCompareKeySeparator = [string][char]0x1F


function Get-DmfCompareDefaultIgnores {
    return @($Script:DmfCompareDefaultIgnores)
}


function Test-DmfIgnoredField {
    param([Parameter(Mandatory)][string]$Name, [AllowEmptyCollection()][string[]]$Patterns)
    foreach ($p in $Patterns) { if ($Name -like $p) { return $true } }
    return $false
}


function ConvertTo-DmfComparableValue {
    <#
    .SYNOPSIS
        Normalises a field value so equivalent representations compare equal.

    .DESCRIPTION
        Without -Strict:
          - $null, '' and whitespace-only  -> $null
          - booleans and 'true/false/yes/no' strings (any case) -> 'true' / 'false'
          - numbers -> shortest invariant decimal text; strings with a fraction or
            exponent ('1.50', '1E3') are normalised the same way, but integer-looking
            strings are left alone so codes such as '0010' keep their leading zeros
          - dates (typed, or ISO-8601 strings) -> UTC round-trip text; the D365
            "no date" sentinel 1900-01-01T00:00:00Z -> $null
          - arrays / nested objects -> compact JSON
          - other strings -> trimmed, case preserved
        With -Strict only $null is returned for $null; everything else is the raw
        string form.
    #>
    param([AllowNull()]$Value, [switch]$Strict)

    if ($null -eq $Value) { return $null }
    if ($Value -is [System.DBNull]) { return $null }

    if ($Strict) {
        if ($Value -is [string]) { return $Value }
        if ($Value -is [array] -or $Value -is [pscustomobject]) { return ($Value | ConvertTo-Json -Compress -Depth 8) }
        return [string]$Value
    }

    $inv = [System.Globalization.CultureInfo]::InvariantCulture

    if ($Value -is [bool]) { return $(if ($Value) { 'true' } else { 'false' }) }

    if ($Value -is [DateTime]) {
        $utc = if ($Value.Kind -eq [System.DateTimeKind]::Unspecified) { [DateTime]::SpecifyKind($Value, [System.DateTimeKind]::Utc) } else { $Value.ToUniversalTime() }
        if ($utc.Year -eq 1900 -and $utc.Month -eq 1 -and $utc.Day -eq 1 -and $utc.TimeOfDay.Ticks -eq 0) { return $null }
        return $utc.ToString('yyyy-MM-ddTHH:mm:ss.fffffffZ', $inv)
    }
    if ($Value -is [DateTimeOffset]) {
        $utc = $Value.UtcDateTime
        if ($utc.Year -eq 1900 -and $utc.Month -eq 1 -and $utc.Day -eq 1 -and $utc.TimeOfDay.Ticks -eq 0) { return $null }
        return $utc.ToString('yyyy-MM-ddTHH:mm:ss.fffffffZ', $inv)
    }

    if ($Value -is [byte] -or $Value -is [int16] -or $Value -is [int] -or $Value -is [long] -or
        $Value -is [single] -or $Value -is [double] -or $Value -is [decimal] -or $Value -is [uint16] -or $Value -is [uint32] -or $Value -is [uint64]) {
        if ($Value -is [single] -or $Value -is [double]) {
            # Go through the shortest round-trip text: a direct [decimal] cast of a
            # double keeps its binary noise on newer .NET (0.01 -> 0.0100000000000000002...),
            # so the same number held as a double and as text would not compare equal.
            $d = [decimal]0
            if ([decimal]::TryParse($Value.ToString('R', $inv), [System.Globalization.NumberStyles]::Float, $inv, [ref]$d)) { return $d.ToString('G29', $inv) }
            return $Value.ToString('R', $inv)
        }
        try { return ([decimal]$Value).ToString('G29', $inv) } catch { return $Value.ToString($inv) }
    }

    if ($Value -is [string]) {
        $s = $Value.Trim()
        if ($s -eq '') { return $null }
        switch ($s.ToLowerInvariant()) {
            'true'  { return 'true' }
            'false' { return 'false' }
            'yes'   { return 'true' }
            'no'    { return 'false' }
        }
        # fraction / exponent -> normalise; plain integers are left as text
        if ($s -match '^[-+]?(\d+\.\d*|\.\d+|\d+)([eE][-+]?\d+)?$' -and ($s -match '[.eE]')) {
            $d = 0
            if ([decimal]::TryParse($s, [System.Globalization.NumberStyles]::Float, $inv, [ref]$d)) { return $d.ToString('G29', $inv) }
        }
        if ($s -match '^\d{4}-\d{2}-\d{2}(T|$)') {
            $dto = [DateTimeOffset]::MinValue
            $styles = [System.Globalization.DateTimeStyles]::AssumeUniversal -bor [System.Globalization.DateTimeStyles]::AdjustToUniversal
            if ([DateTimeOffset]::TryParse($s, $inv, $styles, [ref]$dto)) {
                $utc = $dto.UtcDateTime
                if ($utc.Year -eq 1900 -and $utc.Month -eq 1 -and $utc.Day -eq 1 -and $utc.TimeOfDay.Ticks -eq 0) { return $null }
                return $utc.ToString('yyyy-MM-ddTHH:mm:ss.fffffffZ', $inv)
            }
        }
        return $s
    }

    if ($Value -is [array] -or $Value -is [System.Collections.IList] -or $Value -is [pscustomobject] -or $Value -is [hashtable]) {
        return ($Value | ConvertTo-Json -Compress -Depth 8)
    }

    return [string]$Value
}


function Get-DmfCompareKey {
    <#
    .SYNOPSIS  Composite key string (normalised values joined with U+001F) for a record.
    #>
    param(
        [Parameter(Mandatory)]$Record,
        [Parameter(Mandatory)][AllowEmptyCollection()][string[]]$KeyFields,
        [switch]$Strict
    )
    $parts = foreach ($k in $KeyFields) {
        $p = $Record.PSObject.Properties[$k]
        $v = if ($null -ne $p) { ConvertTo-DmfComparableValue -Value $p.Value -Strict:$Strict } else { $null }
        if ($null -eq $v) { '' } else { [string]$v }
    }
    return (@($parts) -join $Script:DmfCompareKeySeparator)
}


function Get-DmfRecordFieldNames {
    param([Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Records)
    $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
    $list = [System.Collections.Generic.List[string]]::new()
    foreach ($r in $Records) { foreach ($p in $r.PSObject.Properties) { if ($seen.Add($p.Name)) { $list.Add($p.Name) } } }
    return $list.ToArray()
}


function Resolve-DmfDuplicateKeyRecords {
    <#
    .SYNOPSIS
        Matches the records of both sides that share one key.

    .DESCRIPTION
        Equal records are matched one to one.  The key does not say which of
        the others belong together, so they are not paired: each is returned
        for the side that has it.  The result does not depend on the order the
        records were pulled in.

    .PARAMETER Fields
        Fields to compare (the key fields are equal already).

    .OUTPUTS
        [pscustomobject]  EqualCount, ReferenceOnly[], DifferenceOnly[]
    #>
    param(
        [Parameter(Mandatory)][object[]]$Reference,
        [Parameter(Mandatory)][object[]]$Difference,
        [Parameter(Mandatory)][AllowEmptyCollection()][string[]]$Fields,
        [switch]$Strict
    )
    $textOf = {
        param($rec)
        $values = foreach ($f in $Fields) {
            $p = $rec.PSObject.Properties[$f]
            $v = ConvertTo-DmfComparableValue -Value $(if ($null -ne $p) { $p.Value } else { $null }) -Strict:$Strict
            # U+001E stands for null, which -Strict tells apart from ''
            if ($null -eq $v) { [string][char]0x1E } else { [string]$v }
        }
        @($values) -join $Script:DmfCompareKeySeparator
    }

    $byText = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::Ordinal)
    foreach ($rec in $Difference) {
        $text = & $textOf $rec
        if (-not $byText.ContainsKey($text)) { $byText[$text] = [System.Collections.Generic.Queue[object]]::new() }
        $byText[$text].Enqueue($rec)
    }
    $equal   = 0
    $refOnly = [System.Collections.Generic.List[object]]::new()
    foreach ($rec in $Reference) {
        $text = & $textOf $rec
        if ($byText.ContainsKey($text) -and $byText[$text].Count -gt 0) { [void]$byText[$text].Dequeue(); $equal++ }
        else { $refOnly.Add($rec) }
    }
    $diffOnly = [System.Collections.Generic.List[object]]::new()
    foreach ($queue in $byText.Values) { foreach ($rec in $queue) { $diffOnly.Add($rec) } }

    return [pscustomobject]@{
        EqualCount     = $equal
        ReferenceOnly  = $refOnly.ToArray()
        DifferenceOnly = $diffOnly.ToArray()
    }
}


function Compare-DmfEntityRecords {
    <#
    .SYNOPSIS
        Compares two record sets of one entity.

    .PARAMETER KeyFields
        Record identity.  Ignored fields are removed from the key; if nothing
        remains the comparison is keyless (every common non-ignored field forms
        the key, so only Added / Removed can be detected).

    .PARAMETER SingleRecordCompany
        For an entity with one record per company (snapshot singleRecord):
        the legal entity.  When the comparison would be keyless and each side
        holds at most one record, the two records are paired and compared field
        by field, keyed as dataAreaId = this value.  With more records the
        comparison stays keyless.

    .PARAMETER ReferenceFields / DifferenceFields
        Field lists from the snapshot envelopes; derived from the records when
        omitted.  Used for schema drift and to avoid flagging a field that one
        side never had as a per-record change.

    .OUTPUTS
        [pscustomobject]  KeyFields, Keyless, ReferenceCount, DifferenceCount,
        Added[], Removed[], Changed[] (Key, KeyValues, Fields[] of Field /
        ReferenceValue / DifferenceValue), UnchangedCount, KeyCollisions
        (Reference[], Difference[]: one key per record beyond the first that
        has it; these records are compared too), SchemaDrift (ReferenceOnly[], DifferenceOnly[]),
        IgnoredFields[], SingleRecord
    #>
    param(
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Reference,
        [Parameter(Mandatory)][AllowEmptyCollection()][object[]]$Difference,
        [AllowEmptyCollection()][string[]]$KeyFields = @(),
        [AllowEmptyString()][string]$SingleRecordCompany,
        [AllowEmptyCollection()][string[]]$IgnorePatterns,
        [AllowEmptyCollection()][string[]]$ReferenceFields,
        [AllowEmptyCollection()][string[]]$DifferenceFields,
        [switch]$Strict
    )

    if (-not $PSBoundParameters.ContainsKey('IgnorePatterns')) { $IgnorePatterns = Get-DmfCompareDefaultIgnores }
    if ($null -eq $IgnorePatterns) { $IgnorePatterns = @() }

    # @() around each if: an empty result would otherwise collapse to $null
    # (and a one-element result to a scalar) when an if is used as an expression.
    $refFields  = @(if ($ReferenceFields  -and $ReferenceFields.Count  -gt 0) { $ReferenceFields }  else { Get-DmfRecordFieldNames -Records $Reference })
    $diffFields = @(if ($DifferenceFields -and $DifferenceFields.Count -gt 0) { $DifferenceFields } else { Get-DmfRecordFieldNames -Records $Difference })

    $refSet  = [System.Collections.Generic.HashSet[string]]::new([string[]]$refFields,  [System.StringComparer]::OrdinalIgnoreCase)
    $diffSet = [System.Collections.Generic.HashSet[string]]::new([string[]]$diffFields, [System.StringComparer]::OrdinalIgnoreCase)

    $ignoredSeen = [System.Collections.Generic.List[string]]::new()
    $common      = [System.Collections.Generic.List[string]]::new()
    $refOnly     = [System.Collections.Generic.List[string]]::new()
    $diffOnly    = [System.Collections.Generic.List[string]]::new()
    # Field names match without regard to case (the sets above, and record
    # property lookup, already do), so de-duplicate the union the same way:
    # Select-Object -Unique is case-sensitive, and a DMF column (NAME) against
    # an OData property (Name) would otherwise be compared and reported twice.
    # The Reference side's spelling is kept.
    $unionSeen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $union     = @($refFields + $diffFields | Where-Object { $null -ne $_ -and $unionSeen.Add([string]$_) })
    foreach ($f in $union) {
        if (Test-DmfIgnoredField -Name $f -Patterns $IgnorePatterns) { $ignoredSeen.Add($f); continue }
        $inRef = $refSet.Contains($f); $inDiff = $diffSet.Contains($f)
        if ($inRef -and $inDiff) { $common.Add($f) }
        elseif ($inRef)          { $refOnly.Add($f) }
        else                     { $diffOnly.Add($f) }
    }

    $effectiveKey = @($KeyFields | Where-Object { $_ -and -not (Test-DmfIgnoredField -Name $_ -Patterns $IgnorePatterns) })
    $keyless = ($effectiveKey.Count -eq 0)
    $keyUsed = @(if ($keyless) { $common } else { $effectiveKey })
    # One record per company on each side: pair them instead of a keyless compare.
    $singleRecord = ($keyless -and $SingleRecordCompany -and $Reference.Count -le 1 -and $Difference.Count -le 1)
    if ($singleRecord) { $keyless = $false; $keyUsed = @('dataAreaId') }

    $build = {
        param($records)
        $dict = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
        $collisions = [System.Collections.Generic.List[string]]::new()
        foreach ($r in $records) {
            $k = if ($singleRecord) { $SingleRecordCompany } else { Get-DmfCompareKey -Record $r -KeyFields $keyUsed -Strict:$Strict }
            if ($dict.ContainsKey($k)) { $collisions.Add($k) }
            else { $dict[$k] = [System.Collections.Generic.List[object]]::new(1) }
            $dict[$k].Add($r)
        }
        return @{ Dict = $dict; Collisions = $collisions }
    }
    $ref  = & $build $Reference
    $diff = & $build $Difference

    $added     = [System.Collections.Generic.List[object]]::new()
    $removed   = [System.Collections.Generic.List[object]]::new()
    $changed   = [System.Collections.Generic.List[object]]::new()
    $unchanged = 0
    $valueFields = @($common | Where-Object { $effectiveKey -notcontains $_ })
    $addedByKey  = @{}      # key on both sides, more records in Difference
    $paired      = [System.Collections.Generic.List[object]]::new()

    foreach ($k in $ref.Dict.Keys) {
        $refRecs = $ref.Dict[$k]
        if (-not $diff.Dict.ContainsKey($k)) { $removed.AddRange($refRecs); continue }
        $diffRecs = $diff.Dict[$k]
        if ($keyless) {
            # The key is the whole record, so only the number of copies can differ.
            $same = [Math]::Min($refRecs.Count, $diffRecs.Count)
            $unchanged += $same
            for ($i = $same; $i -lt $refRecs.Count; $i++) { $removed.Add($refRecs[$i]) }
            if ($diffRecs.Count -gt $same) { $addedByKey[$k] = @(for ($i = $same; $i -lt $diffRecs.Count; $i++) { $diffRecs[$i] }) }
            continue
        }
        if ($refRecs.Count -eq 1 -and $diffRecs.Count -eq 1) {
            $paired.Add(@($k, $refRecs[0], $diffRecs[0]))
            continue
        }
        $m = Resolve-DmfDuplicateKeyRecords -Reference $refRecs.ToArray() -Difference $diffRecs.ToArray() -Fields $valueFields -Strict:$Strict
        $unchanged += $m.EqualCount
        foreach ($x in $m.ReferenceOnly) { $removed.Add($x) }
        if ($m.DifferenceOnly.Count -gt 0) { $addedByKey[$k] = $m.DifferenceOnly }
    }

    foreach ($pair in $paired) {
        $k = $pair[0]; $a = $pair[1]; $b = $pair[2]
        $fieldChanges = [System.Collections.Generic.List[object]]::new()
        foreach ($f in $valueFields) {
            $pa = $a.PSObject.Properties[$f]; $pb = $b.PSObject.Properties[$f]
            # Most values are the same on both sides; only normalise the rest.
            # (Equal dates can still differ in kind, so they always go through.)
            $ra = if ($null -ne $pa) { $pa.Value } else { $null }
            $rb = if ($null -ne $pb) { $pb.Value } else { $null }
            if ([object]::Equals($ra, $rb) -and $ra -isnot [DateTime]) { continue }
            $va = ConvertTo-DmfComparableValue -Value $ra -Strict:$Strict
            $vb = ConvertTo-DmfComparableValue -Value $rb -Strict:$Strict
            $equal = if ($null -eq $va -and $null -eq $vb) { $true }
                     elseif ($null -eq $va -or $null -eq $vb) { $false }
                     else { [string]::Equals([string]$va, [string]$vb, [System.StringComparison]::Ordinal) }
            if (-not $equal) {
                $fieldChanges.Add([pscustomobject]@{
                    Field           = $f
                    ReferenceValue  = $ra
                    DifferenceValue = $rb
                })
            }
        }
        if ($fieldChanges.Count -eq 0) { $unchanged++; continue }

        $keyValues = [ordered]@{}
        if ($singleRecord) { $keyValues['dataAreaId'] = $SingleRecordCompany }
        else { foreach ($kf in $keyUsed) { $p = $a.PSObject.Properties[$kf]; $keyValues[$kf] = $(if ($null -ne $p) { $p.Value } else { $null }) } }
        $changed.Add([pscustomobject]@{
            Key       = $k
            KeyValues = $keyValues
            Fields    = $fieldChanges.ToArray()
            Reference = $a
            Difference = $b
        })
    }
    foreach ($k in $diff.Dict.Keys) {
        if (-not $ref.Dict.ContainsKey($k)) { $added.AddRange($diff.Dict[$k]) }
        elseif ($addedByKey.ContainsKey($k)) { foreach ($x in $addedByKey[$k]) { $added.Add($x) } }
    }

    return [pscustomobject]@{
        KeyFields       = $keyUsed
        Keyless         = $keyless
        ReferenceCount  = $Reference.Count
        DifferenceCount = $Difference.Count
        Added           = $added.ToArray()
        Removed         = $removed.ToArray()
        Changed         = $changed.ToArray()
        UnchangedCount  = $unchanged
        KeyCollisions   = [pscustomobject]@{ Reference = $ref.Collisions.ToArray(); Difference = $diff.Collisions.ToArray() }
        SchemaDrift     = [pscustomobject]@{ ReferenceOnly = $refOnly.ToArray(); DifferenceOnly = $diffOnly.ToArray() }
        IgnoredFields   = $ignoredSeen.ToArray()
        SingleRecord    = [bool]$singleRecord
    }
}


function Get-DmfSnapshotFilesInFolder {
    param([Parameter(Mandatory)][string]$Folder, [AllowEmptyCollection()][string[]]$Entity)
    $files = @(Get-ChildItem -LiteralPath $Folder -Filter '*.json' -File | Where-Object { $_.Name -ne '_pull.json' })
    if ($Entity -and $Entity.Count -gt 0) {
        $files = @($files | Where-Object {
            $base = [System.IO.Path]::GetFileNameWithoutExtension($_.Name)
            $hit = $false
            foreach ($pat in $Entity) { if ($base -like $pat) { $hit = $true; break } }
            $hit
        })
    }
    return $files
}


function Get-DmfRecordCompany {
    <#
    .SYNOPSIS
        The company a record belongs to, or '' for a shared record.
    .DESCRIPTION
        dataAreaId (any case) when the record has one; otherwise, for scoped
        records such as number sequences, SCOPEVALUE when SCOPETYPE is DataArea.
        Anything else is treated as shared.
    #>
    param($Record)
    if ($null -eq $Record) { return '' }
    $p = $Record.PSObject.Properties['dataAreaId']
    if ($null -ne $p -and -not [string]::IsNullOrWhiteSpace([string]$p.Value)) { return ([string]$p.Value).Trim() }
    $st = $Record.PSObject.Properties['SCOPETYPE']
    $sv = $Record.PSObject.Properties['SCOPEVALUE']
    if ($null -ne $st -and $null -ne $sv -and [string]$st.Value -eq 'DataArea') { return ([string]$sv.Value).Trim() }
    return ''
}

function Select-DmfCompanyRecords {
    <#
    .SYNOPSIS
        Keeps the records of the given companies plus every shared record.
    .DESCRIPTION
        For entities that hold every company's rows in one export (number
        sequences, for example), so a compare can be limited to the companies
        in scope.  Company ids match without regard to case.
    #>
    param(
        [AllowNull()][AllowEmptyCollection()][object[]]$Records,
        [Parameter(Mandatory)][string[]]$Company
    )
    if ($null -eq $Records) { return ,@() }
    $set = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($c in $Company) { if ($c) { [void]$set.Add($c.Trim()) } }
    $kept = [System.Collections.Generic.List[object]]::new()
    foreach ($r in $Records) {
        $co = Get-DmfRecordCompany -Record $r
        if ($co -eq '' -or $set.Contains($co)) { $kept.Add($r) }
    }
    return ,$kept.ToArray()
}

function ConvertTo-DmfUtcDate {
    <# .SYNOPSIS  A pulledAt value (text, or a date once PowerShell 7 has parsed it) as a UTC date; $null when it is neither. #>
    param([AllowNull()]$Value)
    if ($Value -is [DateTime]) { return $Value.ToUniversalTime() }
    $dto    = [DateTimeOffset]::MinValue
    $styles = [System.Globalization.DateTimeStyles]::AssumeUniversal -bor [System.Globalization.DateTimeStyles]::AdjustToUniversal
    if ([DateTimeOffset]::TryParse([string]$Value, [System.Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$dto)) { return $dto.UtcDateTime }
    return $null
}


function Get-DmfStaleFileReason {
    <#
    .SYNOPSIS
        Why a snapshot file is out of date, or '' when it is current.
    .DESCRIPTION
        A pull that fails keeps the entity's previous file.  The pull index then
        says Failed (or NotPublic, Disabled ...) while the file is still there.
        A file written after that entry is current: the run that wrote it
        stopped before it could update the index.
    #>
    param([Parameter(Mandatory)]$Index, [Parameter(Mandatory)]$Snapshot)
    if (-not $Index.entities.ContainsKey($Snapshot.Entity)) { return '' }
    $e = $Index.entities[$Snapshot.Entity]
    $status = if ($e.Contains('status')) { [string]$e['status'] } else { '' }
    if ($status -in '', 'Pulled', 'Truncated') { return '' }
    $fileDate  = ConvertTo-DmfUtcDate $Snapshot.PulledAt
    $entryDate = ConvertTo-DmfUtcDate $(if ($e.Contains('pulledAt')) { $e['pulledAt'] } else { $null })
    if ($null -ne $fileDate -and $null -ne $entryDate -and $fileDate -gt $entryDate) { return '' }
    $when   = if ($null -ne $fileDate) { $fileDate.ToString('yyyy-MM-dd HH:mm', [System.Globalization.CultureInfo]::InvariantCulture) + ' UTC' } else { 'an unknown date' }
    $reason = if ($e.Contains('reason')) { [string]$e['reason'] } else { '' }
    return "file from $when; the last pull ended as $status$(if ($reason) { " -- $reason" })"
}


function Compare-DmfSnapshotFolders {
    <#
    .SYNOPSIS
        Compares every entity snapshot in two data/<env>/<LE>/ folders.

    .PARAMETER Entity
        Wildcard patterns matched against the entity label / file name.

    .PARAMETER KeyOverride
        Hashtable @{ 'Entity label' = 'Field1','Field2' } replacing stored keys.

    .OUTPUTS
        [pscustomobject]  Reference (Path, Index), Difference (Path, Index),
        IgnorePatterns, Entities[] each with: Entity, Status
        (Compared | OnlyInReference | OnlyInDifference | NotPulled), Reason,
        Reference (snapshot or $null), Difference (snapshot or $null), Result
        (Compare-DmfEntityRecords output or $null), KeyFieldsDiffer, Truncated,
        StaleReference / StaleDifference (why that side's file is out of
        date, or ''), Expected (NotPulled only: no side failed -- the entity is not
        OData-enabled, turned off, without a data file or out of scope)
    #>
    param(
        [Parameter(Mandatory)][string]$ReferencePath,
        [Parameter(Mandatory)][string]$DifferencePath,
        [AllowEmptyCollection()][string[]]$Entity,
        [AllowEmptyCollection()][string[]]$Template,
        [AllowEmptyCollection()][string[]]$IgnorePatterns,
        [hashtable]$KeyOverride,
        [AllowEmptyCollection()][string[]]$Company,
        [switch]$Strict
    )

    if (-not $PSBoundParameters.ContainsKey('IgnorePatterns')) { $IgnorePatterns = Get-DmfCompareDefaultIgnores }
    if ($null -eq $IgnorePatterns) { $IgnorePatterns = @() }
    foreach ($p in $ReferencePath, $DifferencePath) {
        if (-not (Test-Path -LiteralPath $p -PathType Container)) { throw "Snapshot folder not found: '$p'" }
    }

    $refIndex  = Read-DmfPullIndex -Folder $ReferencePath
    $diffIndex = Read-DmfPullIndex -Folder $DifferencePath

    # OData property names and DMF column names differ in case and sometimes in
    # spelling, so an OData pull against converted DMF packages reports schema
    # drift and keyless entities that are not real differences.
    $refSource  = Get-DmfPullSource -Index $refIndex
    $diffSource = Get-DmfPullSource -Index $diffIndex
    foreach ($s in @(@{ Path = $ReferencePath; Source = $refSource }, @{ Path = $DifferencePath; Source = $diffSource })) {
        if ($s.Source -eq 'mixed') { Write-Warn "'$($s.Path)' holds both OData pulls and converted DMF packages; entities from the two are compared as they are." }
    }
    if ($refSource -and $diffSource -and $refSource -ne 'mixed' -and $diffSource -ne 'mixed' -and $refSource -ne $diffSource) {
        Write-Warn "Comparing $(if ($refSource -eq 'odata') { 'an OData pull' } else { 'converted DMF packages' }) (Reference) with $(if ($diffSource -eq 'odata') { 'an OData pull' } else { 'converted DMF packages' }) (Difference): field names and keys differ between the two, so expect schema drift that is not a data difference."
    }

    # -Template: keep only entities that either side's pull index attributes to
    # a matching template (package).  Wildcards allowed.
    $templateScope = $null
    if ($Template -and $Template.Count -gt 0) {
        $templateScope = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($index in $refIndex, $diffIndex) {
            foreach ($name in $index.entities.Keys) {
                $e = $index.entities[$name]
                $tpls = if ($e.Contains('templates')) { @($e['templates']) } else { @() }
                foreach ($t in $tpls) { foreach ($pat in $Template) { if ([string]$t -like $pat) { [void]$templateScope.Add($name); break } } }
            }
        }
    }

    $load = {
        param($folder)
        $map = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($f in (Get-DmfSnapshotFilesInFolder -Folder $folder -Entity $Entity)) {
            try {
                $s = Read-DmfEntitySnapshot -Path $f.FullName
                if ($Company -and @($Company).Count -gt 0) { $s.Records = Select-DmfCompanyRecords -Records @($s.Records) -Company $Company }
                $map[$s.Entity] = $s
            } catch { Write-Warn "Skipping '$($f.FullName)': $($_.Exception.Message)" }
        }
        return $map
    }
    $refSnaps  = & $load $ReferencePath
    $diffSnaps = & $load $DifferencePath

    # Entities a pull index lists but neither folder has data for.  Without them
    # a pull that failed on both sides would leave no trace in the report.
    $notPulled = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($index in $refIndex, $diffIndex) {
        foreach ($name in $index.entities.Keys) {
            if ($refSnaps.ContainsKey($name) -or $diffSnaps.ContainsKey($name)) { continue }
            if ($Entity -and $Entity.Count -gt 0) {
                # same test as Get-DmfSnapshotFilesInFolder, which sees file names
                $base = [System.IO.Path]::GetFileNameWithoutExtension((Get-DmfSnapshotFileName -EntityName $name))
                if (@($Entity | Where-Object { $base -like $_ -or $name -like $_ }).Count -eq 0) { continue }
            }
            [void]$notPulled.Add($name)
        }
    }

    $names = @(@($refSnaps.Keys) + @($diffSnaps.Keys) + @($notPulled) | Select-Object -Unique | Sort-Object)
    if ($null -ne $templateScope) { $names = @($names | Where-Object { $templateScope.Contains($_) }) }
    $indexReason = {
        param($index, $name)
        if ($index.entities.ContainsKey($name)) {
            $e = $index.entities[$name]
            $st = if ($e.Contains('status')) { [string]$e['status'] } else { '' }
            $rs = if ($e.Contains('reason')) { [string]$e['reason'] } else { '' }
            if ($st -eq 'Pulled' -or $st -eq 'Truncated') { $rs = 'but its file is missing or could not be read' }
            if ($rs) { return "$st -- $rs" } else { return $st }
        }
        return 'not in scope of that pull'
    }
    # Reasons that are no cause for concern when both sides give one of them.
    $isExpected = {
        param($index, $name)
        if (-not $index.entities.ContainsKey($name)) { return $true }
        $e = $index.entities[$name]
        return ($e.Contains('status') -and [string]$e['status'] -in 'NotPublic', 'Disabled', 'NoDataFile')
    }

    $entities = [System.Collections.Generic.List[object]]::new()
    foreach ($name in $names) {
        $inRef = $refSnaps.ContainsKey($name); $inDiff = $diffSnaps.ContainsKey($name)
        $item = [pscustomobject]@{
            Entity          = $name
            Status          = 'Compared'
            Reason          = ''
            Reference       = $(if ($inRef)  { $refSnaps[$name] }  else { $null })
            Difference      = $(if ($inDiff) { $diffSnaps[$name] } else { $null })
            Result          = $null
            KeyFieldsDiffer = $false
            Truncated       = $false
            StaleReference  = $(if ($inRef)  { Get-DmfStaleFileReason -Index $refIndex  -Snapshot $refSnaps[$name] }  else { '' })
            StaleDifference = $(if ($inDiff) { Get-DmfStaleFileReason -Index $diffIndex -Snapshot $diffSnaps[$name] } else { '' })
            Expected        = $false
        }
        if (-not $inRef -and -not $inDiff) {
            $item.Status   = 'NotPulled'
            $item.Reason   = "Reference: $(& $indexReason $refIndex $name); Difference: $(& $indexReason $diffIndex $name)"
            $item.Expected = (& $isExpected $refIndex $name) -and (& $isExpected $diffIndex $name)
            $entities.Add($item); continue
        }
        if (-not $inDiff) { $item.Status = 'OnlyInReference';  $item.Reason = & $indexReason $diffIndex $name; $entities.Add($item); continue }
        if (-not $inRef)  { $item.Status = 'OnlyInDifference'; $item.Reason = & $indexReason $refIndex  $name; $entities.Add($item); continue }

        $a = $refSnaps[$name]; $b = $diffSnaps[$name]
        $keys = @($a.KeyFields)
        if ($KeyOverride -and $KeyOverride.ContainsKey($name)) { $keys = @($KeyOverride[$name]) }
        elseif ((@($a.KeyFields) -join ',') -ne (@($b.KeyFields) -join ',')) {
            $item.KeyFieldsDiffer = $true
            Write-Warn "'$name': key fields differ between sides ($(@($a.KeyFields) -join ',') vs $(@($b.KeyFields) -join ',')); using the Reference side's."
        }
        $item.Truncated = ($a.Truncated -or $b.Truncated)
        $single = if ($a.SingleRecord -or $b.SingleRecord) { [string]$(if ($a.LegalEntity) { $a.LegalEntity } else { $b.LegalEntity }) } else { '' }
        $item.Result = Compare-DmfEntityRecords -Reference $a.Records -Difference $b.Records -KeyFields $keys `
            -IgnorePatterns $IgnorePatterns -ReferenceFields $a.Fields -DifferenceFields $b.Fields -SingleRecordCompany $single -Strict:$Strict
        $entities.Add($item)
    }

    $comparison = [pscustomobject]@{
        Reference      = [pscustomobject]@{ Path = $ReferencePath;  Index = $refIndex }
        Difference     = [pscustomobject]@{ Path = $DifferencePath; Index = $diffIndex }
        IgnorePatterns = @($IgnorePatterns)
        TemplateFilter = @($Template)
        CompanyFilter  = @($Company)
        Entities       = $entities.ToArray()
        Templates      = @()
    }
    $comparison.Templates = @(Get-DmfCompareTemplateSummary -Comparison $comparison)
    return $comparison
}


function Get-DmfCompareTemplateSummary {
    <#
    .SYNOPSIS
        Rolls the per-entity results up to the templates (packages) that the
        two pull indexes attribute them to.
    .DESCRIPTION
        An entity belongs to every template listed for it on either side.  A
        template that appears in only one index is still reported, so a package
        pulled on one side but never on the other shows up as such.
    .OUTPUTS
        Objects: Template, Entities (names), EntityCount, Compared, Identical,
        WithChanges, Added, Removed, Changed, OnlyInReference, OnlyInDifference,
        NotPulled, InReferenceIndex, InDifferenceIndex
    #>
    param([Parameter(Mandatory)]$Comparison)

    $byEntity = [hashtable]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($e in $Comparison.Entities) { $byEntity[$e.Entity] = $e }

    # template -> set of entity names, and which side's index knows the template
    $members = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $sides   = @{ Reference = $Comparison.Reference.Index; Difference = $Comparison.Difference.Index }
    foreach ($side in $sides.Keys) {
        $index = $sides[$side]
        if ($null -eq $index -or $null -eq $index.entities) { continue }
        foreach ($name in $index.entities.Keys) {
            if (-not $byEntity.ContainsKey($name)) { continue }     # filtered out
            $e = $index.entities[$name]
            $tpls = if ($e.Contains('templates')) { @($e['templates']) } else { @() }
            foreach ($t in $tpls) {
                $t = [string]$t
                if (-not $t) { continue }
                if (-not $members.ContainsKey($t)) {
                    $members[$t] = @{ Names = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase); Reference = $false; Difference = $false }
                }
                [void]$members[$t].Names.Add($name)
                $members[$t][$side] = $true
            }
        }
    }

    foreach ($t in ($members.Keys | Sort-Object)) {
        $m = $members[$t]
        $names = @($m.Names | Sort-Object)
        $s = [ordered]@{ Compared = 0; Identical = 0; WithChanges = 0; Added = 0; Removed = 0; Changed = 0; OnlyInReference = 0; OnlyInDifference = 0; NotPulled = 0 }
        foreach ($n in $names) {
            $e = $byEntity[$n]
            # if/elseif rather than switch: 'continue' inside a switch only leaves
            # the switch, so one-sided entities would fall through into the
            # compared counters.
            if ($e.Status -eq 'OnlyInReference')  { $s.OnlyInReference++;  continue }
            if ($e.Status -eq 'OnlyInDifference') { $s.OnlyInDifference++; continue }
            if ($e.Status -eq 'NotPulled')        { $s.NotPulled++;        continue }
            if ($null -eq $e.Result) { continue }
            $s.Compared++
            $r = $e.Result
            $delta = $r.Added.Count + $r.Removed.Count + $r.Changed.Count
            if ($delta -eq 0) { $s.Identical++ } else { $s.WithChanges++ }
            $s.Added += $r.Added.Count; $s.Removed += $r.Removed.Count; $s.Changed += $r.Changed.Count
        }
        [pscustomobject]@{
            Template          = $t
            Entities          = $names
            EntityCount       = $names.Count
            Compared          = $s.Compared
            Identical         = $s.Identical
            WithChanges       = $s.WithChanges
            Added             = $s.Added
            Removed           = $s.Removed
            Changed           = $s.Changed
            OnlyInReference   = $s.OnlyInReference
            OnlyInDifference  = $s.OnlyInDifference
            NotPulled         = $s.NotPulled
            InReferenceIndex  = [bool]$m.Reference
            InDifferenceIndex = [bool]$m.Difference
        }
    }
}


function ConvertTo-DmfCompareFindings {
    <#
    .SYNOPSIS
        Flattens a comparison into one object per finding (CSV-friendly).
    .OUTPUTS
        Objects: Entity, ChangeType (Added | Removed | Changed | EntityOnlyInReference |
        EntityOnlyInDifference | EntityNotPulled | StaleFile | SchemaDrift | KeyCollision), Key, Field,
        ReferenceValue, DifferenceValue, Record
    #>
    param([Parameter(Mandatory)]$Comparison)

    $keyText = { param($rec, $fields) (@(foreach ($f in $fields) { $p = $rec.PSObject.Properties[$f]; "$f=$(if ($null -ne $p) { $p.Value })" }) -join '; ') }
    $emit = { param($e, $t, $k, $f, $rv, $dv, $rec)
        [pscustomobject]@{ Entity = $e; ChangeType = $t; Key = $k; Field = $f; ReferenceValue = $rv; DifferenceValue = $dv; Record = $rec }
    }

    foreach ($item in $Comparison.Entities) {
        $e = $item.Entity
        if ($item.StaleReference)  { & $emit $e 'StaleFile' $null $null $item.StaleReference $null $null }
        if ($item.StaleDifference) { & $emit $e 'StaleFile' $null $null $null $item.StaleDifference $null }
        if ($item.Status -eq 'OnlyInReference')  { & $emit $e 'EntityOnlyInReference'  $null $null $null $null $null; continue }
        if ($item.Status -eq 'OnlyInDifference') { & $emit $e 'EntityOnlyInDifference' $null $null $null $null $null; continue }
        if ($item.Status -eq 'NotPulled')        { & $emit $e 'EntityNotPulled'        $null $null $null $null $null; continue }
        $r = $item.Result
        foreach ($f in $r.SchemaDrift.ReferenceOnly)  { & $emit $e 'SchemaDrift' $null $f 'present' $null $null }
        foreach ($f in $r.SchemaDrift.DifferenceOnly) { & $emit $e 'SchemaDrift' $null $f $null 'present' $null }
        foreach ($k in $r.KeyCollisions.Reference)  { & $emit $e 'KeyCollision' ($k -replace [regex]::Escape($Script:DmfCompareKeySeparator), '; ') $null 'duplicate key' $null $null }
        foreach ($k in $r.KeyCollisions.Difference) { & $emit $e 'KeyCollision' ($k -replace [regex]::Escape($Script:DmfCompareKeySeparator), '; ') $null $null 'duplicate key' $null }
        foreach ($rec in $r.Removed) { & $emit $e 'Removed' (& $keyText $rec $r.KeyFields) $null $null $null $rec }
        foreach ($rec in $r.Added)   { & $emit $e 'Added'   (& $keyText $rec $r.KeyFields) $null $null $null $rec }
        foreach ($c in $r.Changed) {
            $k = & $keyText $c.Reference $r.KeyFields
            foreach ($fc in $c.Fields) { & $emit $e 'Changed' $k $fc.Field $fc.ReferenceValue $fc.DifferenceValue $null }
        }
    }
}
