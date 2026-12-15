#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0' }
<#
    Unit tests for lib/DmfChangeList.ps1 (Compare-EnvironmentData.ps1
    -ReportStyle ChangeList): bucketing, category resolution, action wording,
    masking, and a full render over tests/fixtures/changelist, whose two
    folders differ in every section.  Also checks that the default Analysis
    report is untouched.
#>
Set-StrictMode -Version Latest

BeforeAll {
    $repoRoot = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
    $libPath  = Join-Path $repoRoot 'lib'
    . (Join-Path $libPath 'DmfOutput.ps1')
    . (Join-Path $libPath 'DmfTemplate.ps1')
    . (Join-Path $libPath 'DmfPull.ps1')
    . (Join-Path $libPath 'DmfCompare.ps1')
    . (Join-Path $libPath 'DmfHtml.ps1')
    . (Join-Path $libPath 'DmfChangeList.ps1')
    $Script:LineWidth = 80
    $Script:Version   = 'test'
    $clRoot    = Join-Path $repoRoot 'tests\fixtures\changelist'
    $refPath   = Join-Path $clRoot 'ref\USMF'
    $diffPath  = Join-Path $clRoot 'diff\USMF'
    $resources = Join-Path $clRoot 'resources'
    $bullets   = [string]::new([char]0x2022, 4)

    # Returns the HTML between one section heading and the next.
    function Get-Section {
        param([string]$Html, [string]$Id)
        $start = $Html.IndexOf("id=""$Id""")
        if ($start -lt 0) { return '' }
        $next = $Html.IndexOf('<section class="section cl-section"', $start + 1)
        if ($next -lt 0) { $next = $Html.IndexOf('<footer>', $start) }
        return $Html.Substring($start, $next - $start)
    }
}

Describe 'Get-DmfChangeListAction' {
    It 'words each change type as what to do in the reference environment' {
        Get-DmfChangeListAction -ChangeType Added   | Should -BeExactly 'Add to reference'
        Get-DmfChangeListAction -ChangeType Removed | Should -BeExactly 'Remove from reference'
        Get-DmfChangeListAction -ChangeType Changed | Should -BeExactly 'Change in reference'
    }
}

Describe 'ConvertTo-DmfMaskedValue' {
    It 'keeps only the last 4 characters' {
        ConvertTo-DmfMaskedValue -Value '9876543210' | Should -BeExactly ($bullets + '3210')
        ConvertTo-DmfMaskedValue -Value 'ABCDE'      | Should -BeExactly ($bullets + 'BCDE')
        ConvertTo-DmfMaskedValue -Value 123456789    | Should -BeExactly ($bullets + '6789')
    }
    It 'masks values shorter than 5 characters completely' {
        ConvertTo-DmfMaskedValue -Value 'ABCD' | Should -BeExactly $bullets
        ConvertTo-DmfMaskedValue -Value 'Q7Z'  | Should -BeExactly $bullets
        ConvertTo-DmfMaskedValue -Value 7      | Should -BeExactly $bullets
    }
    It 'leaves null and empty alone' {
        ConvertTo-DmfMaskedValue -Value $null | Should -BeNullOrEmpty
        ConvertTo-DmfMaskedValue -Value ''    | Should -BeExactly ''
    }
}

Describe 'Default lists' {
    It 'masks bank fields under OData and DMF staging names, and not the account keys' {
        $m = Resolve-DmfChangeListMaskPatterns -Entity 'Currencies' -Patterns (Get-DmfChangeListDefaultMaskFields)
        foreach ($f in 'BankAccountNumber', 'BANKACCOUNTNUMBER', 'IntermediaryBankAccountNumber', 'RoutingNumber', 'ROUTINGNUMBER',
                       'IBAN', 'BankIBAN', 'SWIFTCode', 'SWIFTCODE', 'SWIFTNO') {
            Test-DmfChangeListPattern -Name $f -Patterns $m | Should -Not -BeNullOrEmpty -Because $f
        }
        foreach ($f in 'CustomerAccountNumber', 'VendorAccountNumber', 'BankAccountId', 'RoutingNumberType', 'Name', 'TaxRegistrationNumber',
                       'ACCOUNTNUM', 'AccountNumber', 'REGISTRATIONNUM', 'SWIFT') {
            Test-DmfChangeListPattern -Name $f -Patterns $m | Should -BeNullOrEmpty -Because $f
        }
    }
    It 'masks the generic account and registration names only in bank account entities' {
        $all = Get-DmfChangeListDefaultMaskFields
        foreach ($entity in 'Bank accounts', 'Customer bank accounts', 'Vendor bank accounts', 'Worker bank accounts') {
            $m = Resolve-DmfChangeListMaskPatterns -Entity $entity -Patterns $all
            foreach ($f in 'ACCOUNTNUM', 'AccountNumber', 'REGISTRATIONNUM', 'SWIFT', 'IBAN') {
                Test-DmfChangeListPattern -Name $f -Patterns $m | Should -Not -BeNullOrEmpty -Because "$entity / $f"
            }
        }
        foreach ($entity in 'Customers V3', 'Vendors V2', 'Main accounts', '') {
            $m = Resolve-DmfChangeListMaskPatterns -Entity $entity -Patterns $all
            foreach ($f in 'ACCOUNTNUM', 'AccountNumber') {
                Test-DmfChangeListPattern -Name $f -Patterns $m | Should -BeNullOrEmpty -Because "$entity / $f"
            }
        }
    }
    It 'never matches a scoped pattern that was not resolved' {
        Test-DmfChangeListPattern -Name 'ACCOUNTNUM' -Patterns @('*bank account*::ACCOUNTNUM') | Should -BeNullOrEmpty
    }
    It 'lists environment-specific entities by their real labels' {
        $d = Get-DmfChangeListDefaultDoNotApply
        $d | Should -Contain 'User information'
        $d | Should -Contain 'Security user role association'
        $d | Should -Contain 'Batch job'
        $catalog = Get-Content -LiteralPath (Join-Path $repoRoot 'resources\entity-catalog.json') -Raw | ConvertFrom-Json
        $labels = @($catalog.entities.PSObject.Properties | ForEach-Object { [string]$_.Value.label })
        foreach ($l in $d) { $labels | Should -Contain $l -Because "'$l' should be a label in entity-catalog.json" }
    }
}

Describe 'Get-DmfChangeListBucket' {
    It 'sends Parameters and Reference to Apply' {
        (Get-DmfChangeListBucket -Entity 'Currencies' -Category 'Reference').Bucket  | Should -Be 'Apply'
        (Get-DmfChangeListBucket -Entity 'AR params'  -Category 'Parameters').Bucket | Should -Be 'Apply'
        $b = Get-DmfChangeListBucket -Entity 'Currencies' -Category 'reference'
        $b.Bucket | Should -Be 'Apply'; $b.Category | Should -BeExactly 'Reference'
    }
    It 'sends Master and unknown categories to Review' {
        $m = Get-DmfChangeListBucket -Entity 'Customers V3' -Category 'Master'
        $m.Bucket | Should -Be 'Review'; $m.CategoryKnown | Should -BeTrue
        $u = Get-DmfChangeListBucket -Entity 'Mystery' -Category ''
        $u.Bucket | Should -Be 'Review'; $u.CategoryKnown | Should -BeFalse
        $c = Get-DmfChangeListBucket -Entity 'Batch thing' -Category 'Configuration'
        $c.Bucket | Should -Be 'Review'; $c.CategoryKnown | Should -BeFalse; $c.Category | Should -Be 'Configuration'
    }
    It 'sends Document and Transaction to counts only' {
        (Get-DmfChangeListBucket -Entity 'Sales order headers' -Category 'Transaction').Bucket | Should -Be 'CountOnly'
        (Get-DmfChangeListBucket -Entity 'Documents attached'  -Category 'Document').Bucket    | Should -Be 'CountOnly'
    }
    It 'applies -ListOnly and -DoNotApply wildcards before the category, DoNotApply first' {
        $l = Get-DmfChangeListBucket -Entity 'Workflow version' -Category 'Reference' -ListOnly 'Workflow*'
        $l.Bucket | Should -Be 'ListOnly'; $l.Pattern | Should -Be 'Workflow*'
        (Get-DmfChangeListBucket -Entity 'Workflow version' -Category 'Reference' -ListOnly 'Workflow*' -DoNotApply 'Workflow v*').Bucket | Should -Be 'DoNotApply'
        (Get-DmfChangeListBucket -Entity 'User information' -Category 'Master' -DoNotApply (Get-DmfChangeListDefaultDoNotApply)).Bucket | Should -Be 'DoNotApply'
        (Get-DmfChangeListBucket -Entity 'Currencies' -Category 'Reference' -ListOnly 'Workflow*' -DoNotApply (Get-DmfChangeListDefaultDoNotApply)).Bucket | Should -Be 'Apply'
    }
}

Describe 'Resolve-DmfEntityCategory' {
    BeforeAll {
        $snapRef  = Read-DmfEntitySnapshot -Path (Join-Path $refPath 'Currencies.json')
        $snapDiff = Read-DmfEntitySnapshot -Path (Join-Path $diffPath 'Currencies.json')
        $plain    = Read-DmfEntitySnapshot -Path (Join-Path $diffPath 'Customer groups.json')
    }
    It 'takes the envelope entityCategory before template.json' {
        # template.json says Parameters for Currencies; the files say Reference
        $r = Resolve-DmfEntityCategory -Entity 'Currencies' -Snapshots @($snapDiff, $snapRef) -Templates '010 - System Setup' -ResourcesPath $resources
        $r.Category | Should -Be 'Reference'
        $r.Source   | Should -Be 'snapshot'
    }
    It 'falls back to the _pull.json entry, then template.json' {
        $entry = [ordered]@{ status = 'Pulled'; entityCategory = 'Reference' }
        (Resolve-DmfEntityCategory -Entity 'Bank accounts' -Snapshots @($plain) -IndexEntries @($entry) -Templates '100 - Bank' -ResourcesPath $resources).Source | Should -Be 'pull index'
        $t = Resolve-DmfEntityCategory -Entity 'Customer groups' -Snapshots @($plain) -Templates '010 - System Setup' -ResourcesPath $resources
        $t.Category | Should -Be 'Reference'
        $t.Source   | Should -Be 'template.json (010 - System Setup)'
    }
    It 'returns an empty category when nothing records one' {
        $n = Resolve-DmfEntityCategory -Entity 'Customer groups' -Snapshots @($plain) -Templates '999 - Custom' -ResourcesPath $resources
        $n.Category | Should -BeExactly ''
        $n.Source   | Should -Be 'none'
    }
}

Describe 'Read-DmfSnapshotEnvelopeExtras' {
    It 'finds entityCategory written after the records and ignores a record field of that name' {
        $p = Join-Path $TestDrive 'late.json'
        $json = '{ "entity": "X", "keyFields": [], "records": [ { "entityCategory": "Master", "Code": "A" } ], "entityCategory": "Parameters", "applicationVersion": "10.0.41" }'
        [System.IO.File]::WriteAllText($p, $json)
        $x = Read-DmfSnapshotEnvelopeExtras -Path $p
        $x.EntityCategory     | Should -Be 'Parameters'
        $x.ApplicationVersion | Should -Be '10.0.41'
    }
    It 'returns empty values when the envelope has neither' {
        $x = Read-DmfSnapshotEnvelopeExtras -Path (Join-Path $diffPath 'Customer groups.json')
        $x.EntityCategory     | Should -BeExactly ''
        $x.ApplicationVersion | Should -BeExactly ''
    }
}

Describe 'Change-list report (fixtures)' {
    BeforeAll {
        $cmp = Compare-DmfSnapshotFolders -ReferencePath $refPath -DifferencePath $diffPath 3>$null 6>$null
        $cl  = New-DmfChangeList -Comparison $cmp -ResourcesPath $resources -ListOnly 'Workflow*' -DoNotApply (Get-DmfChangeListDefaultDoNotApply)
        $refInfo  = Get-DmfChangeListSideInfo -Side $cmp.Reference
        $diffInfo = Get-DmfChangeListSideInfo -Side $cmp.Difference
        $html = ConvertTo-DmfChangeListHtml -ChangeList $cl -ReferenceInfo $refInfo -DifferenceInfo $diffInfo -MaskPatterns (Get-DmfChangeListDefaultMaskFields)
        $byName = @{}; foreach ($e in $cl.Entities) { $byName[$e.Entity] = $e }
        $secrets = '9876543210', '1234567890', '4444333322', 'GB29NWBK60161331926819', 'NWBKGB2L', 'Q7Z', '5555666677', '1111222233', '123456789'
    }

    It 'puts every entity in the expected bucket' {
        $byName['Currencies'].Bucket          | Should -Be 'Apply'
        $byName['Customer groups'].Bucket     | Should -Be 'Apply'
        $byName['Customer groups'].CategorySource | Should -Be 'template.json (010 - System Setup)'
        $byName['Bank accounts'].Bucket       | Should -Be 'Apply'
        $byName['Bank accounts'].CategorySource | Should -Be 'pull index'
        $byName['Bank account trap'].Bucket   | Should -Be 'Apply'
        $byName['Customers V3'].Bucket        | Should -Be 'Review'
        $byName['Mystery settings'].Bucket    | Should -Be 'Review'
        $byName['Mystery settings'].CategoryKnown | Should -BeFalse
        $byName['Workflow version'].Bucket    | Should -Be 'ListOnly'
        $byName['User information'].Bucket    | Should -Be 'DoNotApply'
        $byName['Sales order headers'].Bucket | Should -Be 'CountOnly'
        $byName['Documents attached'].Bucket  | Should -Be 'CountOnly'
    }

    It 'renders the sections in order' {
        $ids = 'cl-summary', 'cl-apply', 'cl-review', 'cl-listed', 'cl-donotapply'
        $pos = @(foreach ($id in $ids) { $html.IndexOf("id=""$id""") })
        foreach ($p in $pos) { $p | Should -BeGreaterThan 0 }
        for ($i = 1; $i -lt $pos.Count; $i++) { $pos[$i] | Should -BeGreaterThan $pos[$i - 1] }
    }

    It 'summarises versions, drift first, blind spots and document / transaction counts' {
        $s = Get-Section -Html $html -Id 'cl-summary'
        $html | Should -Match 'application version: 10\.0\.41'
        $html | Should -Match 'application version: not recorded'
        $s.IndexOf('cl-drift') | Should -BeLessThan $s.IndexOf('Counts per section')
        $s | Should -Match '<td>Currencies</td><td class="mono"></td><td class="mono">Symbol</td>'
        $s | Should -Not -Match '<td>Documents attached</td><td class="mono">DocumentId'       # an empty side is not drift
        $s | Should -Match 'cl-oneside"><td>Entity on one side only</td><td>Sites</td>'
        $s | Should -Match 'cl-keyless"><td>Keyless entity</td><td>Bank account trap</td>'
        $s | Should -Match 'cl-collision"><td>Key collisions</td><td>Mystery settings</td>'
        $s | Should -Match 'cl-truncated"><td>Truncated pull</td><td>Customer groups</td>'
        $s | Should -Match 'cl-template-oneside"><td>Template on one side only</td><td>300 - Inventory</td>'
        $s | Should -Match '<td>Sales order headers</td><td>Transaction</td><td class="r">1</td>'
        $s | Should -Match '<td>Documents attached</td><td>Document</td><td class="r">0</td><td class="r">1</td>'
        $s | Should -Match 'data-bucket="Apply"><td>[^<]*</td><td class="r">4</td><td class="r">4</td><td class="r">3</td><td class="r">1</td><td class="r">3</td>'
    }

    It 'lists one Apply row per difference with the action, grouped by template' {
        $a = Get-Section -Html $html -Id 'cl-apply'
        ([regex]::Matches($a, '<tr class="k-(add|rem|chg)"')).Count | Should -Be 7
        $a | Should -Match '<tr class="k-add"><td>010 - System Setup</td><td>Currencies</td><td><span class="kv"><b>CurrencyCode</b>=USD</span></td>.*Add to reference'
        $a | Should -Match '<tr class="k-rem"><td>010 - System Setup</td><td>Currencies</td><td><span class="kv"><b>CurrencyCode</b>=OLD</span></td>.*Remove from reference'
        $a | Should -Match '<td><span class="mono">Name</span></td><td><span class="diff-old">UAE Dirham</span></td><td><span class="diff-new">United Arab Emirates Dirham</span></td><td><span class="badge b-chg">Change in reference</span>'
        $a | Should -Match 'Wholesale customers'
        $a.IndexOf('data-template="010 - System Setup"') | Should -BeLessThan $a.IndexOf('data-template="100 - Bank"')
        $a | Should -Not -Match 'Customers V3|Workflow version|User information|Sales order headers'
    }

    It 'collapses Review entities with their counts and flags unknown categories' {
        $r = Get-Section -Html $html -Id 'cl-review'
        $r | Should -Match '<details class="entity" data-entity="Customers V3"'      # not open
        $r | Should -Match 'Customers V3</span><span class="counts">added 1 &bull; removed 0 &bull; changed 1'
        $r | Should -Match 'Category unknown</span><span class="name">Mystery settings'
        $r | Should -Match 'Contoso Retail Seattle'
        ([regex]::Matches($r, '<tr class="k-(add|rem|chg)"')).Count | Should -Be 6      # Mystery settings: key A is not unique, so 1 removed and 2 added, plus B
        $r | Should -Match '<tr class="k-add">.*<td>Mystery settings</td>.*<b>Value</b>=3'
    }

    It 'lists ListOnly records per side without field-level differences' {
        $l = Get-Section -Html $html -Id 'cl-listed'
        $l | Should -Match 'Take <b>Workflow version</b> as a whole from the difference side'
        $l | Should -Match 'WF-001</span></td><td>yes \(differs\)</td><td>yes \(differs\)</td>'
        $l | Should -Match 'WF-002</span></td><td>yes</td><td>&mdash;</td>'
        $l | Should -Match 'WF-003</span></td><td>&mdash;</td><td>yes</td>'
        $html | Should -Not -Match 'approval notes|Retired flow|New flow'
    }

    It 'shows Do-not-apply entities by count only' {
        $d = Get-Section -Html $html -Id 'cl-donotapply'
        $d | Should -Match '<td>User information</td><td class="mono">User information</td><td class="r">1</td><td class="r">0</td><td class="r">1</td>'
        $html | Should -Not -Match 'contoso\.com'
    }

    It 'never shows a masked value in full, in text, keys or attributes' {
        foreach ($s in $secrets) { $html.Contains($s) | Should -BeFalse -Because "'$s' is a masked value" }
        $html | Should -Match ([regex]::Escape($bullets + '3210'))
        $html | Should -Match ([regex]::Escape($bullets + '6819'))
        $html | Should -Match ('<b>BankAccountNumber</b>=<span class="cl-masked">' + [regex]::Escape($bullets + '6677'))   # keyless key column
        $html | Should -Match ('<b>RoutingNumber</b>=<span class="cl-masked">' + [regex]::Escape($bullets) + '</span>')    # 'Q7Z' is too short to show any of it
        foreach ($m in [regex]::Matches($html, '\s[\w-]+="([^"]*)"')) {
            foreach ($s in $secrets) { $m.Groups[1].Value.Contains($s) | Should -BeFalse }
        }
    }

    It 'shows the values when the default mask is turned off, and masks any field asked for' {
        $plain = ConvertTo-DmfChangeListHtml -ChangeList $cl -ReferenceInfo $refInfo -DifferenceInfo $diffInfo -MaskPatterns @()
        $plain | Should -Match '9876543210'
        $plain | Should -Match 'GB29NWBK60161331926819'
        $custom = ConvertTo-DmfChangeListHtml -ChangeList $cl -ReferenceInfo $refInfo -DifferenceInfo $diffInfo -MaskPatterns 'OrganizationName'
        $custom | Should -Not -Match 'Contoso Retail Seattle'
        $custom | Should -Match ([regex]::Escape($bullets + 'ttle'))
        $custom | Should -Match '9876543210'
    }

    It 'caps rows per entity and says how many were left out' {
        $capped = ConvertTo-DmfChangeListHtml -ChangeList $cl -ReferenceInfo $refInfo -DifferenceInfo $diffInfo -MaskPatterns (Get-DmfChangeListDefaultMaskFields) -MaxRowsPerEntity 1
        $a = Get-Section -Html $capped -Id 'cl-apply'
        ([regex]::Matches($a, '<tr class="k-(add|rem|chg)"')).Count | Should -Be 4
        $a | Should -Match '2 more row\(s\) not shown \(-MaxRowsPerEntity 1\)'
    }

    It 'is self-contained, with the filter box and the extra CSS only appended' {
        $html | Should -Not -Match '<link|<script src|@import'
        $html | Should -Match '<input id="flt" type="search"'
        $html | Should -Match 'function dmfFilter'
        $html.Contains((Get-DmfReportCss)) | Should -BeTrue
        $html.Contains((Get-DmfChangeListCss)) | Should -BeTrue
    }
}

Describe 'Compare-EnvironmentData.ps1 -ReportStyle' {
    BeforeAll {
        $script   = Join-Path $repoRoot 'Compare-EnvironmentData.ps1'
        $fixtures = Join-Path $repoRoot 'tests\fixtures\data'
        $envA = Join-Path $fixtures 'env-a\USMF'
        $envB = Join-Path $fixtures 'env-b\USMF'
        $strip = { param($t) $t -replace '\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}', '<ts>' }
    }

    It 'leaves the Analysis report as it was (default and explicit)' {
        $default  = Join-Path $TestDrive 'default.html'
        $explicit = Join-Path $TestDrive 'explicit.html'
        & $script -Folder1 $envA -Folder2 $envB -HtmlPath $default -LogPath '' *> $null
        & $script -Folder1 $envA -Folder2 $envB -HtmlPath $explicit -LogPath '' -ReportStyle Analysis *> $null
        $a = [System.IO.File]::ReadAllText($default)
        $b = [System.IO.File]::ReadAllText($explicit)
        (& $strip $a) | Should -BeExactly (& $strip $b)
        $a | Should -Match 'D365 F&amp;O &mdash; Environment Data Diff'
        $a | Should -Match '<h2>Coverage</h2>'
        $a | Should -Match '<h2>By template \(package\)</h2>'
        $a | Should -Match '<section class="section"><h2>Entities</h2></section>'
        $a | Should -Match "<details class='entity' open data-entity='Currencies'>"
        $a | Should -Not -Match 'cl-|Configuration change list'
        # the shared stylesheet, and nothing else, is in the page
        $css = [regex]::Match($a, '(?s)<style>\r?\n(.*)</style>').Groups[1].Value
        $css.TrimEnd() | Should -BeExactly (Get-DmfReportCss).TrimEnd()
    }

    It 'writes the change list from the script' {
        $out = Join-Path $TestDrive 'changelist.html'
        & $script -Folder1 $refPath -Folder2 $diffPath -HtmlPath $out -LogPath '' -ReportStyle ChangeList -ResourcesPath $resources -ListOnly 'Workflow*' *> $null
        $c = [System.IO.File]::ReadAllText($out)
        $c | Should -Match 'Configuration change list'
        $c | Should -Match 'id="cl-apply"'
        $c | Should -Match 'data-entity="Workflow version"'
        foreach ($s in '9876543210', 'GB29NWBK60161331926819') { $c.Contains($s) | Should -BeFalse }
    }

    It 'turns the default mask and the default do-not-apply list off' {
        $out = Join-Path $TestDrive 'changelist-plain.html'
        & $script -Folder1 $refPath -Folder2 $diffPath -HtmlPath $out -LogPath '' -ReportStyle ChangeList -ResourcesPath $resources -NoDefaultMask -NoDefaultDoNotApply -MaskFields 'IBAN' *> $null
        $c = [System.IO.File]::ReadAllText($out)
        $c | Should -Match '9876543210'
        $c.Contains('GB29NWBK60161331926819') | Should -BeFalse
        $c | Should -Not -Match 'data-entity="Workflow version"[^>]*><summary><span class="badge b-none">take whole'
        (Get-Section -Html $c -Id 'cl-donotapply') | Should -Match 'None in this comparison'
    }
}
