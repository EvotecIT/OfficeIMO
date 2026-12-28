param(
    [string] $SiteRoot = (Join-Path $PSScriptRoot '..\_site')
)

$ErrorActionPreference = 'Stop'

$resolvedSiteRoot = if ([System.IO.Path]::IsPathRooted($SiteRoot)) {
    [System.IO.Path]::GetFullPath($SiteRoot)
} else {
    [System.IO.Path]::GetFullPath((Join-Path (Get-Location) $SiteRoot))
}
$declarationPath = Join-Path $PSScriptRoot '..\..\Build\benchmark-declarations.json'
$areaCatalogPath = Join-Path $PSScriptRoot '..\data\benchmark_areas.json'
$catalogPath = Join-Path $resolvedSiteRoot 'data\benchmarks\evidence\index.json'
$indexPath = Join-Path $resolvedSiteRoot 'data\benchmarks\index.json'
$hubPath = Join-Path $resolvedSiteRoot 'benchmarks\index.html'

foreach ($path in @($catalogPath, $indexPath, $hubPath)) {
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
        throw "The benchmark site output is missing '$path'."
    }
}
if (Test-Path -LiteralPath (Join-Path $resolvedSiteRoot 'benchmarks\archive\index.html') -PathType Leaf) {
    throw 'The retired benchmark archive page is still generated.'
}

# The published catalog carries exactly the declared comparisons and the standard publish policy.
$declarations = Get-Content -LiteralPath $declarationPath -Raw -Encoding UTF8 | ConvertFrom-Json
$catalog = Get-Content -LiteralPath $catalogPath -Raw -Encoding UTF8 | ConvertFrom-Json
if ($catalog.schemaVersion -ne 5) {
    throw "The published benchmark catalog uses schema $($catalog.schemaVersion); only schema 5 is published."
}
$declaredIds = @($declarations.comparisons.comparisonId | Sort-Object)
$catalogIds = @($catalog.comparisons.comparisonId | Sort-Object)
if (($declaredIds -join ',') -cne ($catalogIds -join ',')) {
    throw 'The published catalog does not declare the same comparisons as Build/Benchmarks/Comparisons; run ./Build/Build-BenchmarkData.ps1 and build the site again.'
}
if ($catalog.policy.minimumWarmups -lt 3 -or $catalog.policy.minimumMeasuredSamples -lt 10 -or
    $catalog.policy.confidenceLevel -lt 0.95 -or -not $catalog.policy.requireOutputValidation -or
    @($catalog.policy.publishableRestrictions | Where-Object { $_ -ne 'open' }).Count -gt 0) {
    throw 'The published catalog does not carry the standard publish policy.'
}

# Every recorded result is published beside the catalog with its recorded hash.
foreach ($entry in @($catalog.entries)) {
    $published = Join-Path (Split-Path -Parent $catalogPath) ([string] $entry.artifactRelativePath)
    if (-not (Test-Path -LiteralPath $published -PathType Leaf)) {
        throw "Benchmark result '$($entry.resultPath)' of lane '$($entry.laneKey)' was not published."
    }
    $hash = (Get-FileHash -LiteralPath $published -Algorithm SHA256).Hash
    if (-not [string]::Equals($hash, [string] $entry.resultSha256, [StringComparison]::OrdinalIgnoreCase)) {
        throw "Benchmark result '$($entry.resultPath)' does not match its catalog SHA-256."
    }
}

$restricted = @($declarations.libraries | Where-Object restriction -ne 'open' | ForEach-Object id)
$areaIds = @((Get-Content -LiteralPath $areaCatalogPath -Raw -Encoding UTF8 | ConvertFrom-Json).areas.id)
$index = Get-Content -LiteralPath $indexPath -Raw -Encoding UTF8 | ConvertFrom-Json
$hubHtml = Get-Content -LiteralPath $hubPath -Raw -Encoding UTF8
$problems = [System.Collections.Generic.List[string]]::new()
$comparisonCount = 0
$total = @{ faster = 0; even = 0; slower = 0 }
foreach ($area in @($index.areas)) {
    if ($areaIds -cnotcontains $area.id) { $problems.Add("Area '$($area.id)' is missing from data/benchmark_areas.json.") }
    $areaHtml = Get-Content -LiteralPath (Join-Path $resolvedSiteRoot "benchmarks\$($area.id)\index.html") -Raw -Encoding UTF8
    $areaData = Get-Content -LiteralPath (Join-Path $resolvedSiteRoot "data\benchmarks\$($area.file)") -Raw -Encoding UTF8 | ConvertFrom-Json
    $published = 0
    foreach ($comparison in @($areaData.comparisons)) {
        $comparisonCount++
        $id = [string] $comparison.id
        $runs = @($comparison.runs | Where-Object published)
        $card = [regex]::Match($areaHtml, '<article class="imo-bm-card" id="benchmark-' + [regex]::Escape($id) + '"(?s:.*?)</article>')
        if ($runs.Count -eq 0) {
            # Unpublished comparisons only keep their link, in the list of what isn't published.
            if ($card.Success) { $problems.Add("'$id' has no published run but is shown as a result.") }
            if ($areaHtml -notmatch ('<li id="benchmark-' + [regex]::Escape($id) + '"')) { $problems.Add("The link to '$id' no longer works.") }
            continue
        }
        $published++
        if (-not $card.Success) { $problems.Add("/benchmarks/$($area.id)/ does not show '$id'."); continue }
        $shown = @([regex]::Matches($card.Value, 'href="(/data/benchmarks/evidence/[^"]+)"') | ForEach-Object { $_.Groups[1].Value } | Sort-Object)
        if (($shown -join ',') -cne (@($runs.resultPath | Sort-Object) -join ',')) {
            $problems.Add("'$id' shows the results '$($shown -join ', ')' but '$($runs.resultPath -join ', ')' are published.")
        }
    }
    foreach ($library in $restricted) {
        if ($areaHtml -match ('data-(library|against)="' + [regex]::Escape([System.Net.WebUtility]::HtmlEncode($library)) + '"')) {
            $problems.Add("/benchmarks/$($area.id)/ shows results of '$library', whose licence doesn't allow publishing them.")
        }
    }

    # The summaries on both pages are counts of the results shown below them.
    $listed = [regex]::Match($hubHtml, '<li data-bench-format="' + [regex]::Escape($area.id) + '"(?s:.*?)</li>')
    if ($hubHtml -notmatch ('href="/benchmarks/' + [regex]::Escape($area.id) + '/"')) { $problems.Add("The main page has no link to /benchmarks/$($area.id)/.") }
    if ($listed.Success -ne ($published -gt 0)) { $problems.Add("The main page must list '$($area.id)' only when it has published comparisons.") }
    if ($published -eq 0) { continue }
    # The list of libraries counts the same answers that choosing a library shows.
    $answers = [regex]::Matches($areaHtml, 'data-against="([^"]+)" data-verdict="(\w+)"') | ForEach-Object { $_.Groups[1].Value + '|' + $_.Groups[2].Value } | Group-Object -AsHashTable -AsString -CaseSensitive
    $listedLibraries = @([regex]::Matches($areaHtml, '<li data-bench-library="([^"]+)"(?s:(.*?))</li>'))
    foreach ($library in @($areaData.comparisons.runs | Where-Object published | ForEach-Object contenders | Where-Object { -not $_.isSubject } | ForEach-Object library | Sort-Object -Unique)) {
        $name = [System.Net.WebUtility]::HtmlEncode($library)
        $row = @($listedLibraries | Where-Object { $_.Groups[1].Value -ceq $name })
        if ($row.Count -ne 1) { $problems.Add("/benchmarks/$($area.id)/ doesn't list the results against '$library'."); continue }
        $byKind = @{}
        foreach ($kind in @('faster', 'even', 'slower')) {
            $count = if ($answers -and $answers.ContainsKey("$name|$kind")) { @($answers["$name|$kind"]).Count } else { 0 }
            $byKind[$kind] = $count
            $text = $row[0].Groups[2].Value
            if ($text -match 'data-count' -and $text -notmatch "data-count=""$kind"">$count<" -or ($text -notmatch 'data-count' -and $count)) {
                $problems.Add("/benchmarks/$($area.id)/ doesn't say $count '$kind' against '$library'.")
            }
        }
        $sentence = [regex]::Match($hubHtml, '<li data-bench-format="' + [regex]::Escape($area.id) + '"(?s:.*?)data-bench-rivals>(.*?)</p>').Groups[1].Value
        if ($byKind.slower -gt $byKind.faster + $byKind.even -and $sentence -notmatch ('slower than [^;]*' + [regex]::Escape($name))) {
            $problems.Add("The main page doesn't say that '$library' beats OfficeIMO for '$($area.id)'.")
        }
    }
    $verdicts = @([regex]::Matches($areaHtml, '<details class="imo-bm-run"[^>]* data-verdict="(\w+)"') | ForEach-Object { $_.Groups[1].Value })
    $summary = [regex]::Match($areaHtml, '<section class="imo-bm-answer"(?s:.*?)</section>').Value
    foreach ($kind in @('faster', 'even', 'slower')) {
        $count = @($verdicts | Where-Object { $_ -ceq $kind }).Count
        $total[$kind] += $count
        foreach ($html in @($summary, $listed.Value)) {
            if ($html -notmatch "data-count=""$kind"">$count<") { $problems.Add("The '$($area.id)' summary doesn't say $count '$kind'.") }
        }
    }
}
$summary = [regex]::Match($hubHtml, '<section class="imo-bm-answer"(?s:.*?)</section>').Value
foreach ($kind in $total.Keys) {
    if ($summary -notmatch "data-count=""$kind"">$($total[$kind])<") { $problems.Add("The main page doesn't say $($total[$kind]) '$kind'.") }
}
if ($comparisonCount -ne $declaredIds.Count) {
    $problems.Add("The pages cover $comparisonCount comparisons; $($declaredIds.Count) are declared.")
}
if ($problems.Count -gt 0) {
    throw "The benchmark pages have $($problems.Count) problem(s):`n- $($problems -join "`n- ")"
}

& (Join-Path $PSScriptRoot 'Test-BenchmarkPage.Browser.ps1') -SiteRoot $resolvedSiteRoot

Write-Host "Benchmark pages verified: $comparisonCount declared comparisons across $(@($index.areas).Count) areas, $(@($catalog.entries | Where-Object publish).Count) published lanes."
