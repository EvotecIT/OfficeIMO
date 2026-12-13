# Re-rasterize the saved Access PDF corpus without starting Access or opening databases.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string] $ReferenceDirectory,
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory)][ValidateSet(96, 144, 192)][int] $Dpi
)
$ErrorActionPreference = 'Stop'
$source = (Resolve-Path -LiteralPath $ReferenceDirectory).ProviderPath
$manifest = Get-Content -LiteralPath "$source/reports.json" -Raw -Encoding UTF8 | ConvertFrom-Json
$root = (New-Item -ItemType Directory -Path $OutputDirectory).FullName
foreach ($report in $manifest.reports) {
    $name = $report.database
    if ($name -cnotmatch '^inventory-[0-9]+\.(mdb|accdb)$') { throw "Unexpected report name '$name'." }
    $pdf = "$source/$name.pdf"
    if ((Get-FileHash -LiteralPath $pdf -Algorithm SHA256).Hash -ne $report.pdfSha256) {
        throw "Reference PDF hash mismatch for $name."
    }
    & pdftoppm -r $Dpi -png $pdf "$root/$name-page"
    if ($LASTEXITCODE -ne 0) { throw "PDF rasterization failed for $name." }
    $files = @(Get-ChildItem -LiteralPath $root -Filter "$name-page-*.png")
    if ($files.Count -ne $report.pages.Count) { throw "Page count mismatch for $name." }
    $number = 0
    foreach ($page in $report.pages) {
        $number++
        if ($page.page -ne $number) { throw "Unexpected page number in $name." }
        $page.rasterSha256 = (Get-FileHash -LiteralPath "$root/$name-page-$number.png" -Algorithm SHA256).Hash
    }
    Copy-Item -LiteralPath "$source/$name.json" -Destination $root
}
$manifest | Add-Member -NotePropertyName dpi -NotePropertyValue $Dpi -Force
$manifest | ConvertTo-Json -Depth 20 | Set-Content -LiteralPath "$root/reports.json" -Encoding UTF8
