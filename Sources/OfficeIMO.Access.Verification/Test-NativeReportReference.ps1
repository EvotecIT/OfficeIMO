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
$counts = 6,7,8,9,10,11,12,13,72,73,74,75
$app = $null
try {
    $app = New-Object -ComObject Access.Application
    $app.AutomationSecurity = 3
    if ([int]$app.AutomationSecurity -ne 3) { throw 'Access did not disable active content.' }
    $version = $app.Version
    $security = $app.AutomationSecurity
    $files = foreach ($extension in 'mdb','accdb') {
        foreach ($count in $counts) {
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
                    if ($count -eq 73 -and ($report.Section(1).Controls.Item('Cover').Caption -cne 'Stocktake' -or
                        $report.Section(2).Controls.Item('GrandTotal').ControlSource -cne '=Sum([Units]*[Price])')) {
                        throw "Report sections changed in $copy."
                    }
                    if ($count -eq 13 -and ($report.Controls.Item('Product').ControlSource -cne 'RecordedAt' -or
                        $report.Controls.Item('Amount').ControlSource -cne 'Cost')) { throw "Bound fields changed in $copy." }
                    $level = if ($count -eq 8) { 0 } else { 1 }
                    $keep = switch ($count) { 74 { 1 } 75 { 2 } default { 0 } }
                    if ($level -and $report.GroupLevel(0).KeepTogether -ne $keep) { throw "Group page policy changed in $copy." }
                    $groupField = if ($count -in 9..12) { 'BatchKey' } else { 'Batch' }
                    $orderField = if ($count -in 9..12) { 'DetailKey' } else { 'Units' }
                    if ($level -and ($report.GroupLevel(0).ControlSource -cne $groupField -or
                        $report.GroupLevel(0).SortOrder)) { throw "Group order changed in $copy." }
                    if ($report.GroupLevel($level).ControlSource -cne $orderField -or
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
        try { $app.Quit(2) }
        finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) }
    }
}

# Each fixture control contains exactly one word. Check every token, its owning
# section and relative text position. Native page boundaries remain observations.
function Test-InventoryPages([string] $Path, [int] $Count) {
    $expected = Get-Content -LiteralPath "$Path.json" -Raw -Encoding UTF8 | ConvertFrom-Json
    $orderField = if ($Count -in 9..12) { 'DetailKey' } else { 'Units' }
    if ($expected.OrderField -cne $orderField -or $expected.rows.Count -ne $Count) { throw "Invalid plan for $Path." }
    & pdftotext -raw -bbox "$Path.pdf" "$Path.xml"
    if ($LASTEXITCODE) { throw "PDF text extraction failed for $Path." }
    & pdffonts "$Path.pdf" | Set-Content -LiteralPath "$Path.fonts.txt" -Encoding UTF8
    if ($LASTEXITCODE) { throw "PDF font inspection failed for $Path." }
    & pdftoppm -r 96 -png "$Path.pdf" "$Path-page"
    if ($LASTEXITCODE) { throw "PDF rasterization failed for $Path." }
    [xml] $xml = Get-Content -LiteralPath "$Path.xml" -Raw -Encoding UTF8
    $pages = @($xml.GetElementsByTagName('page'))
    if (!$pages.Count -or ($Count -ge 72 -and $pages.Count -lt 2)) { throw "Missing pages for $Path." }
    if ($expected.pages.Count -ne $pages.Count) { throw "Managed page count differs for $Path." }
    $sectionIndex = 0
    $number = 0
    $details = 0
    $continued = 0.0
    $observations = foreach ($page in $pages) {
        $number++
        $words = @($page.GetElementsByTagName('word'))
        $managed = $expected.pages[$number - 1]
        if ($managed.Number -ne $number -or
            [Math]::Abs($expected.paper.Width / 20 - [double]$page.width) -gt 0.5 -or
            [Math]::Abs($expected.paper.Height / 20 - [double]$page.height) -gt 0.5) {
            throw "Unexpected paper geometry for page $number of $Path."
        }
        $index = 0
        $placementDelta = 0.0
        # The first label establishes the PDF text inset relative to the paper margin.
        $inset = [double]$words[0].yMin - ($expected.paper.TopMargin + 60) / 20
        foreach ($placed in $managed.sections) {
            foreach ($control in $placed.controls) {
                foreach ($part in ([string]$control.value -split '\s+')) {
                    if ($index -ge $words.Count) { throw "Missing $($control.Name) on page $number of $Path." }
                    $token = $words[$index++]
                    $delta = [Math]::Abs([double]$token.yMin - $inset - $control.top / 20)
                    $placementDelta = [Math]::Max($placementDelta, $delta)
                    if ($token.InnerText -cne $part -or $delta -gt 0.5 -or
                        [double]$token.xMin -lt ($control.left / 20 - 0.5) -or
                        [double]$token.xMax -gt (($control.left + $control.Width) / 20 + 0.5) -or
                        [double]$token.yMax -gt (($control.top + $control.Height) / 20 + 0.5)) {
                        throw "Managed placement differs at $($control.Name) on page $number of $Path."
                    }
                }
            }
        }
        if ($index -ne $words.Count) { throw "Missing managed controls on page $number of $Path." }
        $heading = 0
        if ($number -eq 1 -and $Count -eq 73) {
            $cover = $expected.sections[$sectionIndex++]
            $label = $cover.controls[0]
            if ($cover.section -ne 'ReportHeader' -or $words[0].InnerText -cne $label.value -or
                [Math]::Abs([double]$words[0].xMin - [double]$words[1].xMin - ($label.Left - 120) / 20) -gt 0.5 -or
                [Math]::Abs([double]$words[1].yMin - [double]$words[0].yMin - ($cover.Height + 60 - $label.Top) / 20) -gt 0.5 -or
                ([double]$words[0].xMax - [double]$words[0].xMin) -gt ($label.Width / 20 + 0.5) -or
                ([double]$words[0].yMax - [double]$words[0].yMin) -gt ($label.Height / 20 + 0.5)) {
                throw "Unexpected report header in $Path."
            }
            $heading = 1
        }
        if ($words.Count -le (2 + $heading) -or $words[$heading].InnerText -cne 'Inventory' -or $words[-1].InnerText -cne 'Warehouse') {
            throw "Unexpected page header or footer on page $number of $Path."
        }
        $first = $sectionIndex - $heading
        $x = [double]$words[$heading].xMin - 120 / 20
        $y = [double]$words[$heading].yMin - 60 / 20 + $expected.headerHeight / 20 + $continued
        $footerTop = [double]$words[-1].yMin - 30 / 20
        $word = 1 + $heading
        $maxDelta = 0.0
        while ($word -lt $words.Count - 1) {
            if ($sectionIndex -ge $expected.sections.Count) { throw "Extra PDF text on page $number of $Path." }
            $section = $expected.sections[$sectionIndex++]
            if ($section.section -eq 'ReportFooter' -and $number -ne $pages.Count) {
                throw "Report footer precedes the final page in $Path."
            }
            if ($section.section -eq 'Detail') { $details++ }
            foreach ($control in $section.controls) {
                foreach ($part in ([string]$control.value -split '\s+')) {
                    $actual = $words[$word++]
                    if ($actual.InnerText -cne $part) {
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
            }
            $y += $section.Height / 20
        }
        # Access can carry the blank tail of a detail section onto the next page.
        # Derive it from the stored height and page footer, independently of next-page text.
        $continued = [Math]::Max(0.0, $y - $footerTop)
        $bottom = ($section.controls | ForEach-Object { $_.Top + $_.Height } | Measure-Object -Maximum).Maximum
        if ($word -ne $words.Count - 1 -or ($continued -gt 0.5 -and
            ($section.section -ne 'Detail' -or $number -eq $pages.Count -or
             $continued -gt (($section.Height - $bottom) / 20 + 0.5)))) {
            throw "Section overlaps footer on page $number of $Path."
        }
        $raster = "$Path-page-$number.png"
        if (!(Test-Path -LiteralPath $raster)) { throw "Missing page image for $Path page $number." }
        [ordered]@{
            page = $number
            rasterSha256 = (Get-FileHash -LiteralPath $raster).Hash
            widthPoints = [double]$page.width
            heightPoints = [double]$page.height
            firstSection = $first
            sectionCount = $sectionIndex - $first
            continuedPoints = $continued
            words = $words.Count
            maximumVerticalDeltaPoints = $maxDelta
            maximumPlacementDeltaPoints = $placementDelta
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
dotnet $probe --verify-report-settings $root
if ($LASTEXITCODE) { throw 'Saved report paper and margin verification failed.' }
foreach ($count in $counts) {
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
