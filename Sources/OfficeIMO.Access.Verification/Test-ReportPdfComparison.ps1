# Compare a separate renderer with the complete Test-NativeReportReference corpus.
param(
    [Parameter(Mandatory)][string] $ReferenceDirectory,
    [Parameter(Mandatory)][string] $CandidateDirectory,
    [Parameter(Mandatory)][string] $OutputDirectory
)

$ErrorActionPreference = 'Stop'
Get-Command pdftotext -CommandType Application -ErrorAction Stop | Out-Null
$root = [IO.Path]::GetFullPath($ReferenceDirectory)
$candidate = [IO.Path]::GetFullPath($CandidateDirectory)
$output = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $output) { throw 'Use a fresh output directory.' }
[void][IO.Directory]::CreateDirectory($output)
$manifest = Get-Content -LiteralPath (Join-Path $root 'reports.json') -Raw -Encoding UTF8 | ConvertFrom-Json
if (!$manifest.reports.Count) { throw 'Missing reference reports.' }

function Read-ReportPages([string] $Path, [string] $File) {
    $xmlPath = Join-Path $output $File
    & pdftotext -raw -bbox $Path $xmlPath
    if ($LASTEXITCODE) { throw "Cannot extract PDF words from $Path." }
    [xml] $xml = Get-Content -LiteralPath $xmlPath -Raw -Encoding UTF8
    $xml.GetElementsByTagName('page')
}

$results = foreach ($report in $manifest.reports) {
    $name = $report.database
    if ($name -cnotmatch '^inventory-[0-9]+\.(mdb|accdb)$') { throw "Unexpected reference name $name." }
    $source = Join-Path $root "$name.pdf"
    $target = Join-Path $candidate "$name.pdf"
    if ($source -eq $target) { throw 'Use a separate candidate directory.' }
    if ((Get-FileHash -LiteralPath $source).Hash -ne $report.pdfSha256) { throw "Reference changed for $name." }
    $layout = Get-Content -LiteralPath (Join-Path $root "$name.json") -Raw -Encoding UTF8 | ConvertFrom-Json
    $native = @(Read-ReportPages $source "$name.native.xml")
    $rendered = @(Read-ReportPages $target "$name.candidate.xml")
    if (!$native.Count -or $native.Count -ne $report.pages.Count -or $native.Count -ne $layout.pages.Count -or
        $native.Count -ne $rendered.Count) { throw "Page count differs for $name." }
    $pages = for ($p = 0; $p -lt $native.Count; $p++) {
        $number = $p + 1
        $before = $native[$p]
        $after = $rendered[$p]
        if ([Math]::Abs([double]$before.width - [double]$after.width) -gt 0.5 -or
            [Math]::Abs([double]$before.height - [double]$after.height) -gt 0.5) {
            throw "Paper dimensions differ for $name page $number."
        }
        $expected = @($before.GetElementsByTagName('word'))
        $actual = @($after.GetElementsByTagName('word'))
        $controls = @($layout.pages[$p].sections | ForEach-Object {
            foreach ($control in $_.controls) {
                foreach ($part in ([string]$control.value -split '\s+')) {
                    [pscustomobject]@{ bounds = $control; word = $part }
                }
            }
        })
        if (!$actual.Count -or $expected.Count -ne $actual.Count -or $expected.Count -ne $report.pages[$p].words -or
            $expected.Count -ne $controls.Count) { throw "Word count differs for $name page $number." }
        $maxX = $maxY = 0.0
        for ($i = 0; $i -lt $actual.Count; $i++) {
            $a = $expected[$i]
            $b = $actual[$i]
            $control = $controls[$i].bounds
            if ($a.InnerText -cne $b.InnerText -or $a.InnerText -cne $controls[$i].word) {
                throw "Text differs for $name page $number at $($control.Name)."
            }
            # Bound numbers and numeric totals align right. Detail calculations and
            # formatted amounts are text-aligned in the native Inventory design.
            $right = ($control.Name -in 'BatchNumber','Quantity','BatchTotal','GrandTotal' -and $control.value -isnot [string]) -or
                ($name -like 'inventory-13.*' -and $control.Name -in 'Product','Amount')
            $edge = if ($right) { 'xMax' } else { 'xMin' }
            $dx = [Math]::Abs([double]$a.$edge - [double]$b.$edge)
            $dy = [Math]::Abs([double]$a.yMin - [double]$b.yMin)
            $maxX = [Math]::Max($maxX, $dx)
            $maxY = [Math]::Max($maxY, $dy)
            if ($dx -gt 0.5 -or $dy -gt 0.5 -or
                [double]$b.xMin -lt ($control.left / 20 - 0.5) -or
                [double]$b.xMax -gt (($control.left + $control.Width) / 20 + 0.5) -or
                [double]$b.yMin -lt ($control.top / 20 - 0.5) -or
                [double]$b.yMax -gt (($control.top + $control.Height) / 20 + 0.5)) {
                throw "Placement differs for $name page $number at $($control.Name) ($edge delta $dx, top delta $dy)."
            }
        }
        [ordered]@{ page = $number; words = $actual.Count; maxHorizontalPoints = $maxX; maxVerticalPoints = $maxY }
    }
    [ordered]@{
        database = $name
        referenceSha256 = $report.pdfSha256
        candidateSha256 = (Get-FileHash -LiteralPath $target).Hash
        pages = @($pages)
    }
}
$results | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $output 'comparison.json') -Encoding UTF8
