<#
.SYNOPSIS
Times PSWriteOffice workflows that exist in both the checkout and a published release.

.DESCRIPTION
Run each lane in its own pwsh process for each module version (-Lane), because the two versions load different
OfficeIMO assemblies and because a lane's cost depends on what earlier lanes left on the heap and in caches. Each lane runs its warm-up iterations, then its measured iterations, and reports the mean, median and
standard deviation of the time and the mean managed allocation per operation (GC.GetTotalAllocatedBytes, which
includes the PowerShell pipeline the cmdlets run in). Every lane also prints an observation read back from its
output through the file format itself, so the two versions can be checked for doing the same work first:

    pwsh -NoProfile -File PSWriteOffice.Workflows.ps1 -Module <path to PSWriteOffice.psd1> -Fixtures <dir> -Validate

The fixtures are the ones the release comparison runner writes with 'prepare'.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)] [string] $Module,
    [Parameter(Mandatory)] [string] $Fixtures,
    [ValidateRange(0, [int]::MaxValue)] [int] $Warmup = 3,
    [ValidateRange(1, [int]::MaxValue)] [int] $Iterations = 15,
    [string[]] $Lane,
    [switch] $Validate,
    [string] $OutputJson
)

$ErrorActionPreference = 'Stop'
Import-Module $Module -Force
# The checkout's manifest keeps the last released version, so name the engines the module loaded instead.
$version = ([AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -eq 'OfficeIMO.Word' } | Select-Object -First 1).GetName().Version.ToString(3)
$scratch = Join-Path ([IO.Path]::GetTempPath()) ("psoffice-release-" + $PID)
New-Item -ItemType Directory -Path $scratch -Force | Out-Null

$culture = [Globalization.CultureInfo]::InvariantCulture
$start = [datetime]::new(2026, 1, 1)
$rows = foreach ($index in 0..9999) {
    [pscustomobject]@{
        Id       = $index
        Name     = 'Customer ' + $index
        Region   = @('North', 'South', 'East', 'West')[$index % 4]
        Amount   = $index * 1.25
        Date     = $start.AddDays($index % 365)
        Active   = ($index % 2) -eq 0
    }
}
$tableRows = $rows[0..19]

function Get-ZipEntryText([string] $Path, [string] $Entry) {
    $archive = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $reader = [IO.StreamReader]::new($archive.GetEntry($Entry).Open())
        try { $reader.ReadToEnd() } finally { $reader.Dispose() }
    } finally { $archive.Dispose() }
}

function Get-Count([string] $Text, [string] $Value) { ([regex]::Matches($Text, [regex]::Escape($Value))).Count }

$lanes = [ordered]@{
    'ExcelExport10k' = @{
        Run = { param($path) $rows | Export-OfficeExcel -Path $path }
        Observe = { param($path) 'rows=' + @(Import-OfficeExcel -Path $path).Count }
    }
    'ExcelImport10k' = @{
        Run = { param($path) $script:imported = @(Import-OfficeExcel -Path (Join-Path $Fixtures 'excel-10k.xlsx')) }
        Observe = { param($path) 'rows=' + $script:imported.Count + ' names=' + @($script:imported | Where-Object { $_.Name -like 'Customer *' }).Count }
    }
    'CsvExport10k' = @{
        Run = { param($path) $rows | Export-OfficeCsv -Path $path }
        Observe = { param($path) $text = [IO.File]::ReadAllText($path); 'lines=' + ($text.Split("`n", [StringSplitOptions]::RemoveEmptyEntries)).Count + ' customer=' + (Get-Count $text 'Customer ') }
    }
    'CsvImport100k' = @{
        Run = { param($path) $script:imported = @(Import-OfficeCsv -Path (Join-Path $Fixtures 'rows-100k.csv')) }
        Observe = { param($path) 'rows=' + $script:imported.Count + ' coastal=' + @($script:imported | Where-Object { $_.Region -eq 'East, Coastal' }).Count }
    }
    'WordReport' = @{
        Run = {
            param($path)
            New-OfficeWord -Path $path -Force -Content {
                foreach ($section in 0..49) {
                    Add-OfficeWordHeading -Text ('Section ' + $section) -Level Heading1
                    foreach ($paragraph in 0..3) { Add-OfficeWordParagraph -Text ('Paragraph ' + $paragraph + ' reports that Contoso revenue grew in the northern region.') }
                    if ($section % 5 -eq 0) { Add-OfficeWordTable -InputObject $tableRows }
                }
            }
        }
        Observe = { param($path) $xml = Get-ZipEntryText $path 'word/document.xml'; 'paragraphs=' + (Get-Count $xml '<w:p>' ) + '/' + (Get-Count $xml '<w:p ') + ' tables=' + (Get-Count $xml '<w:tbl>') + ' contoso=' + (Get-Count $xml 'Contoso') }
    }
    'WordReadParagraphs' = @{
        Run = { param($path) $script:paragraphs = @(Get-OfficeWordParagraph -Path (Join-Path $Fixtures 'word-report.docx')) }
        Observe = { param($path) 'paragraphs=' + $script:paragraphs.Count + ' contoso=' + @($script:paragraphs | Where-Object { $_.Text -like '*Contoso*' }).Count }
    }
    'PowerPointDeck' = @{
        Run = {
            param($path)
            New-OfficePowerPoint -Path $path -Force -Content {
                foreach ($index in 0..19) {
                    Add-OfficePowerPointSlide -Title ('Contoso review ' + $index) -Content {
                        Add-OfficePowerPointTextBox -Text ('Paragraph ' + $index + ' reports that Contoso revenue grew.')
                        Add-OfficePowerPointTable -InputObject $rows[0..5]
                    }
                }
            }
        }
        Observe = {
            param($path)
            $archive = [IO.Compression.ZipFile]::OpenRead($path)
            try { $slides = @($archive.Entries | Where-Object { $_.FullName -match '^ppt/slides/slide\d+\.xml$' }) } finally { $archive.Dispose() }
            $text = ($slides | ForEach-Object { Get-ZipEntryText $path $_.FullName }) -join ''
            'slides=' + $slides.Count + ' tables=' + (Get-Count $text '<a:tbl>') + ' contoso=' + (Get-Count $text 'Contoso')
        }
    }
    'MarkdownReport' = @{
        Run = {
            param($path)
            New-OfficeMarkdown -Path $path -Force -Content {
                foreach ($section in 0..49) {
                    Add-OfficeMarkdownHeading -Text ('Section ' + $section) -Level 2
                    Add-OfficeMarkdownParagraph -Text ('Contoso revenue grew in section ' + $section + '.')
                    Add-OfficeMarkdownTable -InputObject $tableRows
                }
            }
        }
        Observe = { param($path) $text = [IO.File]::ReadAllText($path); 'headings=' + (Get-Count $text '## ') + ' rows=' + (Get-Count $text "`n|") + ' contoso=' + (Get-Count $text 'Contoso') }
    }
}

$results = foreach ($name in $lanes.Keys) {
    if ($Lane -and -not ($Lane | Where-Object { $name -like $_ })) { continue }
    $definition = $lanes[$name]
    $extension = switch -Wildcard ($name) { 'Excel*' { '.xlsx' } 'Csv*' { '.csv' } 'Word*' { '.docx' } 'PowerPoint*' { '.pptx' } default { '.md' } }
    $path = Join-Path $scratch ($name + $extension)
    if ($Validate) {
        & $definition.Run $path | Out-Null
        "$name`t" + (& $definition.Observe $path)
        continue
    }
    for ($index = 0; $index -lt $Warmup; $index++) { & $definition.Run $path | Out-Null }
    $times = [Collections.Generic.List[double]]::new()
    $allocations = [Collections.Generic.List[double]]::new()
    for ($index = 0; $index -lt $Iterations; $index++) {
        [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
        $before = [GC]::GetTotalAllocatedBytes($true)
        $watch = [Diagnostics.Stopwatch]::StartNew()
        & $definition.Run $path | Out-Null
        $watch.Stop()
        $allocations.Add([GC]::GetTotalAllocatedBytes($true) - $before)
        $times.Add($watch.Elapsed.TotalMilliseconds)
    }
    $sorted = @($times | Sort-Object)
    $middle = [int][math]::Floor($sorted.Count / 2)
    $median = if ($sorted.Count % 2) { $sorted[$middle] } else { ($sorted[$middle - 1] + $sorted[$middle]) / 2 }
    $mean = ($times | Measure-Object -Average).Average
    $deviation = [math]::Sqrt((($times | ForEach-Object { ($_ - $mean) * ($_ - $mean) }) | Measure-Object -Sum).Sum / [math]::Max(1, $times.Count - 1))
    [pscustomobject]@{
        Version     = $version
        Lane        = $name
        MeanMs      = [math]::Round($mean, 2)
        MedianMs    = [math]::Round($median, 2)
        StdDevMs    = [math]::Round($deviation, 2)
        AllocatedMB = [math]::Round((($allocations | Measure-Object -Average).Average) / 1MB, 2)
        Iterations  = $Iterations
    }
}

Remove-Item -LiteralPath $scratch -Recurse -Force
if ($Validate) { "PSWriteOffice with OfficeIMO $version from " + (Get-Module PSWriteOffice).ModuleBase; $results; return }
$results | Format-Table -AutoSize | Out-String -Width 200 | Write-Host
if ($OutputJson) { $results | ConvertTo-Json | Set-Content -LiteralPath $OutputJson -Encoding utf8 }
