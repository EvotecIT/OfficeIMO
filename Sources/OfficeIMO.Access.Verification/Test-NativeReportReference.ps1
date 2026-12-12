param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory)][string] $ArtifactsDirectory
)

$ErrorActionPreference = 'Stop'
if ($env:OS -ne 'Windows_NT') { throw 'Report reference verification needs Windows Access.' }
foreach ($tool in 'pdftotext','pdftoppm','pdffonts') { Get-Command $tool -CommandType Application -ErrorAction Stop | Out-Null }
$root = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $root) { throw 'Use a fresh directory for synthetic report evidence.' }
New-Item -ItemType Directory -Path $root | Out-Null
$build = [IO.Path]::GetFullPath($ArtifactsDirectory)
dotnet build (Join-Path $PSScriptRoot 'OfficeIMO.Access.Verification.csproj') -c Release --artifacts-path $build
if ($LASTEXITCODE) { throw 'The verification consumer build failed.' }
$probe = Join-Path $build 'bin/OfficeIMO.Access.Verification/release/OfficeIMO.Access.Verification.dll'
dotnet $probe --report-reference $root
if ($LASTEXITCODE) { throw 'Report reference creation failed.' }
$app = $null
try {
    $app = New-Object -ComObject Access.Application
    $app.AutomationSecurity = 3
    if ([int]$app.AutomationSecurity -ne 3) { throw 'Access did not disable active content.' }
    $version = $app.Version
    $security = $app.AutomationSecurity
    $files = foreach ($extension in 'mdb','accdb') {
        foreach ($count in 6,8,72) {
            $path = Join-Path $root "inventory-$count.$extension"
            $pdf = "$path.pdf"
            $hash = (Get-FileHash -LiteralPath $path).Hash
            $copy = Join-Path $root "resaved-$count.$extension"
            Copy-Item -LiteralPath $path -Destination $copy
            $app.OpenCurrentDatabase($copy, $true)
            try {
                $app.SaveAsText(3, 'Inventory', "$path.txt")
                $app.DoCmd.OutputTo(3, 'Inventory', 'PDF Format (*.pdf)', $pdf, $false)
                $app.DoCmd.OpenReport('Inventory',1)
                try { $app.DoCmd.Save(3,'Inventory') }
                finally { $app.DoCmd.Close(3,'Inventory',2) }
            } finally { $app.CloseCurrentDatabase() }
            $app.OpenCurrentDatabase($copy, $true)
            try {
                $app.DoCmd.OpenReport('Inventory',1)
                try {
                    $report = $app.Reports.Item('Inventory')
                    $level = if ($count -eq 8) { 0 } else { 1 }
                    if ($report.GroupLevel($level).ControlSource -cne 'Units' -or
                        $report.GroupLevel($level).SortOrder -or $report.GroupLevel($level).GroupHeader -or
                        $report.GroupLevel($level).GroupFooter) { throw "Detail sort changed in $copy." }
                } finally { $app.DoCmd.Close(3,'Inventory',2) }
            } finally { $app.CloseCurrentDatabase() }
            dotnet $probe --verify-report-order $copy $count
            if ($LASTEXITCODE) { throw "Reading saved order failed for $copy." }
            [pscustomobject]@{ Path = $path; Hash = $hash; Count = $count }
        }
    }
} finally {
    if ($app) {
        $app.Quit(2)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
    }
}

# Each fixture control contains exactly one word. Check every token, its owning
# section and relative text position. Native page boundaries remain observations.
function Test-InventoryPages([string] $Path, [int] $Count) {
    $expected = Get-Content -LiteralPath "$Path.json" -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($expected.OrderField -cne 'Units' -or $expected.rows.Count -ne $Count) { throw "Invalid plan for $Path." }
    & pdftotext -raw -bbox "$Path.pdf" "$Path.xml"
    if ($LASTEXITCODE) { throw "PDF text extraction failed for $Path." }
    & pdffonts "$Path.pdf" | Set-Content -LiteralPath "$Path.fonts.txt" -Encoding UTF8
    if ($LASTEXITCODE) { throw "PDF font inspection failed for $Path." }
    & pdftoppm -r 96 -png "$Path.pdf" "$Path-page"
    if ($LASTEXITCODE) { throw "PDF rasterization failed for $Path." }
    [xml] $xml = Get-Content -LiteralPath "$Path.xml" -Raw -Encoding UTF8
    $pages = @($xml.GetElementsByTagName('page'))
    if (!$pages.Count -or ($Count -eq 72 -and $pages.Count -lt 2)) { throw "Missing pages for $Path." }
    $sectionIndex = 0
    $number = 0
    $details = 0
    $observations = foreach ($page in $pages) {
        $number++
        $words = @($page.GetElementsByTagName('word'))
        if ($words.Count -le 2 -or $words[0].InnerText -cne 'Inventory' -or $words[-1].InnerText -cne 'Warehouse') {
            throw "Unexpected page header or footer on page $number of $Path."
        }
        $first = $sectionIndex
        $x = [double]$words[0].xMin - 120 / 20
        $y = [double]$words[0].yMin - 60 / 20 + $expected.headerHeight / 20
        $footerTop = [double]$words[-1].yMin - 30 / 20
        $word = 1
        $maxDelta = 0.0
        while ($word -lt $words.Count - 1) {
            if ($sectionIndex -ge $expected.sections.Count) { throw "Extra PDF text on page $number of $Path." }
            $section = $expected.sections[$sectionIndex++]
            if ($section.section -eq 'Detail') { $details++ }
            foreach ($control in $section.controls) {
                $actual = $words[$word++]
                if ($actual.InnerText -cne [string]$control.value) {
                    throw "Unexpected $($control.Name) on page $number of $Path. Expected $($control.value), observed $($actual.InnerText)."
                }
                $left = $x + $control.Left / 20
                $top = $y + $control.Top / 20
                $delta = [Math]::Abs([double]$actual.yMin - $top)
                $maxDelta = [Math]::Max($maxDelta, $delta)
                if ($delta -gt 0.5 -or [double]$actual.xMin -lt ($left - 0.5) -or
                    [double]$actual.xMax -gt ($left + $control.Width / 20 + 0.5) -or
                    [double]$actual.yMax -gt ($top + $control.Height / 20 + 0.5)) {
                    throw "Text outside expected bounds at $($control.Name) on page $number of $Path."
                }
            }
            $y += $section.Height / 20
        }
        if ($word -ne $words.Count - 1 -or $y -gt ($footerTop + 0.5)) { throw "Section overlaps footer on page $number of $Path." }
        $raster = "$Path-page-$number.png"
        if (!(Test-Path -LiteralPath $raster)) { throw "Missing page image for $Path page $number." }
        [ordered]@{
            page = $number
            rasterSha256 = (Get-FileHash -LiteralPath $raster).Hash
            widthPoints = [double]$page.width
            heightPoints = [double]$page.height
            firstSection = $first
            sectionCount = $sectionIndex - $first
            words = $words.Count
            maximumVerticalDeltaPoints = $maxDelta
        }
    }
    if ($sectionIndex -ne $expected.sections.Count -or $details -ne $Count) { throw "Missing sections for $Path." }
    return $observations
}
$results = foreach ($file in $files) {
    $observations = @(Test-InventoryPages $file.Path $file.Count)
    [ordered]@{
        database = [IO.Path]::GetFileName($file.Path)
        databaseSha256 = $file.Hash
        pdfSha256 = (Get-FileHash -LiteralPath "$($file.Path).pdf").Hash
        pages = $observations
    }
}
foreach ($count in 6,8,72) {
    $jet = $results | Where-Object { $_.database -eq "inventory-$count.mdb" }
    $ace = $results | Where-Object { $_.database -eq "inventory-$count.accdb" }
    if (($jet.pages.rasterSha256 -join ',') -cne ($ace.pages.rasterSha256 -join ',')) {
        throw "The Jet 4 and ACE 12 native page images differ for $count records."
    }
}
[ordered]@{
    accessVersion = $version
    macroAutomationSecurity = $security
    culture = [Globalization.CultureInfo]::CurrentCulture.Name
    writerSha256 = (Get-FileHash -LiteralPath (Join-Path (Split-Path $probe) 'OfficeIMO.Access.dll')).Hash
    reports = $results
} | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $root 'reports.json') -Encoding UTF8
