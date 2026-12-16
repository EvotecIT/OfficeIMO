param(
    [string] $StencilPackagePath,
    [string] $OutputDirectory = (Join-Path $PSScriptRoot '..\..\Artefacts\Examples\Visio'),
    [switch] $Open
)

$ErrorActionPreference = 'Stop'

Import-Module PSWriteOffice -ErrorAction Stop

$repoRoot = if ($env:EVOTEC_GITHUB_ROOT) {
    $env:EVOTEC_GITHUB_ROOT
} elseif ([System.Environment]::OSVersion.Platform -eq [System.PlatformID]::Win32NT) {
    'C:\Support\GitHub'
} else {
    Join-Path $HOME 'Support/GitHub'
}

if (-not $StencilPackagePath) {
    $StencilPackagePath = Join-Path $repoRoot 'OfficeIMO\Assets\VisioTemplates\DrawingWithShapes.vsdx'
}

if (-not (Test-Path -LiteralPath $StencilPackagePath)) {
    throw "Stencil package was not found. Provide -StencilPackagePath with a .vssx, .vstx, or .vsdx file."
}

$null = New-Item -Path $OutputDirectory -ItemType Directory -Force
$path = Join-Path $OutputDirectory 'Example-Visio-PackageStencil.vsdx'
$svgPath = Join-Path $OutputDirectory 'Example-Visio-PackageStencil.svg'
$pngPath = Join-Path $OutputDirectory 'Example-Visio-PackageStencil.png'

$catalog = Import-OfficeVisioStencilCatalog -Path $StencilPackagePath -CatalogName 'Loaded package' -IncludeUnsupportedMasters
$sampleStencils = @(Find-OfficeVisioStencil -Catalog $catalog -First 3)
if ($sampleStencils.Count -eq 0) {
    throw "No stencil masters were discovered in $StencilPackagePath."
}

New-OfficeVisio -Path $path -Title 'Package-backed stencils' -Author 'PSWriteOffice' -Width 10in -Height 6.5in -UseMastersByDefault -RequestRecalcOnOpen {
    Import-OfficeVisioStencilCatalog -Catalog $catalog -Name Package -Default
    VisioTextBox 'Package-backed stencil import' -Left 2.7in -Top 0.51in -Width 4.6in -Height 0.38in -FillColor '#FFFFFF' -StrokeColor '#FFFFFF'
    VisioTextBox "Loaded from $([System.IO.Path]::GetFileName($StencilPackagePath))" -Left 2.4in -Top 0.95in -Width 5.2in -Height 0.26in -FillColor '#FFFFFF' -StrokeColor '#FFFFFF'

    $first = $sampleStencils[0].Id
    $second = if ($sampleStencils.Count -gt 1) { $sampleStencils[1].Id } else { $sampleStencils[0].Id }
    $third = if ($sampleStencils.Count -gt 2) { $sampleStencils[2].Id } else { $sampleStencils[0].Id }

    VisioStencilShape -Stencil $first -Key importedA -Text 'Package master A' -Left 1.213in -Top 2.509in -FillColor '#E0F2FE' -StrokeColor '#0284C7'
    VisioStencilShape -Stencil $second -Key importedB -Text 'Package master B' -Left 4.213in -Top 2.313in -FillColor '#FEF3C7' -StrokeColor '#D97706'
    VisioStencilShape -Stencil $third -Key importedC -Text 'Package master C' -Left 7.213in -Top 2.313in -FillColor '#DCFCE7' -StrokeColor '#16A34A'
    VisioConnector -From importedA -To importedB -Kind Straight -FromSide Right -ToSide Left -EndArrow Triangle -Label 'loaded' -StrokeColor '#0284C7'
    VisioConnector -From importedB -To importedC -Kind Straight -FromSide Right -ToSide Left -EndArrow Triangle -Label 'reused' -StrokeColor '#16A34A'
}

Export-OfficeDocumentImage -Path $path -Page 1 -Format Svg -OutputPath $svgPath | Out-Null
Export-OfficeDocumentImage -Path $path -Page 1 -Format Png -OutputPath $pngPath | Out-Null

if ($Open) {
    Invoke-Item $svgPath
}

[pscustomobject]@{
    Name = 'Package-backed stencils'
    Package = $StencilPackagePath
    Vsdx = $path
    Svg  = $svgPath
    Png  = $pngPath
}
