param(
    [string] $OutputDirectory = (Join-Path $PSScriptRoot '..\..\Artefacts\Examples\Visio'),
    [switch] $Open
)

$ErrorActionPreference = 'Stop'

Import-Module PSWriteOffice -ErrorAction Stop

$null = New-Item -Path $OutputDirectory -ItemType Directory -Force
$path = Join-Path $OutputDirectory 'Example-Visio-ArchitectureMap.vsdx'
$svgPath = Join-Path $OutputDirectory 'Example-Visio-ArchitectureMap.svg'
$pngPath = Join-Path $OutputDirectory 'Example-Visio-ArchitectureMap.png'

New-OfficeVisio -Path $path -Title 'Service architecture map' -Author 'PSWriteOffice' -Width 12in -Height 7.5in -UseMastersByDefault -RequestRecalcOnOpen {
    Import-OfficeVisioStencilCatalog -BuiltIn Architecture -Name Arch -Default
    Import-OfficeVisioStencilCatalog -BuiltIn Cloud -Name Cloud
    Import-OfficeVisioStencilCatalog -BuiltIn SecurityIdentity -Name Security
    Import-OfficeVisioStencilCatalog -BuiltIn DataPlatform -Name Data

    VisioTextBox 'SaaS control plane' -Left 3.9in -Top 0.44in -Width 4.2in -Height 0.42in -FillColor '#FFFFFF' -StrokeColor '#FFFFFF'
    VisioTextBox 'Boundaries, trust points, and platform services are editable Visio shapes.' -Left 2.6in -Top 0.93in -Width 6.8in -Height 0.28in -FillColor '#FFFFFF' -StrokeColor '#FFFFFF'

    VisioShape -Key public -Left 0.325in -Top 1.605in -Width 3.45in -Height 4.55in -FillColor '#F8FAFC' -StrokeColor '#CBD5E1'
    VisioShape -Key private -Left 4in -Top 1.605in -Width 4.5in -Height 4.55in -FillColor '#EFF6FF' -StrokeColor '#93C5FD'
    VisioShape -Key datazone -Left 8.9in -Top 1.605in -Width 2.4in -Height 4.55in -FillColor '#F0FDFA' -StrokeColor '#5EEAD4'
    VisioTextBox 'Edge' -Left 1.15in -Top 1.7in -Width 1.8in -Height 0.3in -FillColor '#F8FAFC' -StrokeColor '#F8FAFC'
    VisioTextBox 'Application' -Left 5.1in -Top 1.7in -Width 2.3in -Height 0.3in -FillColor '#EFF6FF' -StrokeColor '#EFF6FF'
    VisioTextBox 'Data' -Left 9.2in -Top 1.7in -Width 1.8in -Height 0.3in -FillColor '#F0FDFA' -StrokeColor '#F0FDFA'

    VisioStencilShape -Catalog Arch -Stencil actor -Key user -Text 'Users' -Left 0.35in -Top 3.25in -FillColor '#E0F2FE' -StrokeColor '#0284C7'
    VisioStencilShape -Catalog Cloud -Stencil gateway -Key gateway -Text 'API gateway' -Left 1.675in -Top 2.1in -FillColor '#DBEAFE' -StrokeColor '#2563EB'
    VisioStencilShape -Catalog Security -Stencil policy -Key policy -Text 'Policy' -Left 1.675in -Top 4.325in -FillColor '#FEF3C7' -StrokeColor '#D97706'
    VisioStencilShape -Catalog Arch -Stencil service -Key api -Text 'Public API' -Left 3.7in -Top 2.1in -FillColor '#E0E7FF' -StrokeColor '#4F46E5'
    VisioStencilShape -Catalog Cloud -Stencil function -Key worker -Text 'Workers' -Left 5.775in -Top 2.15in -FillColor '#DCFCE7' -StrokeColor '#16A34A'
    VisioStencilShape -Catalog Arch -Stencil queue -Key queue -Text 'Queue' -Left 5.65in -Top 4.3in -FillColor '#CCFBF1' -StrokeColor '#0D9488'
    VisioStencilShape -Catalog Data -Stencil database -Key sql -Text 'Operational DB' -Left 8.525in -Top 2.15in -FillColor '#F5F3FF' -StrokeColor '#7C3AED'
    VisioStencilShape -Catalog Arch -Stencil storage -Key archive -Text 'Archive' -Left 8.45in -Top 4.3in -FillColor '#FAE8FF' -StrokeColor '#C026D3'
    VisioStencilShape -Catalog Cloud -Stencil monitoring -Key monitor -Text 'Telemetry' -Left 10.59in -Top 1.34in -FillColor '#FFE4E6' -StrokeColor '#E11D48'

    VisioConnector -From user -To gateway -Kind Straight -FromSide Right -ToSide Left -EndArrow Triangle -StrokeColor '#2563EB'
    VisioConnector -From gateway -To api -Kind Straight -FromSide Right -ToSide Left -EndArrow Triangle -Label 'HTTPS' -StrokeColor '#2563EB'
    VisioConnector -From policy -To gateway -Kind Straight -FromSide Top -ToSide Bottom -EndArrow Triangle -StrokeColor '#D97706'
    VisioConnector -From api -To worker -Kind Straight -FromSide Right -ToSide Left -EndArrow Triangle -Label 'commands' -StrokeColor '#16A34A'
    VisioConnector -From worker -To sql -Kind Straight -FromSide Right -ToSide Left -EndArrow Triangle -Label 'write' -StrokeColor '#7C3AED'
    VisioConnector -From worker -To queue -Kind Straight -FromSide Bottom -ToSide Top -EndArrow Triangle -Label 'async' -StrokeColor '#0D9488'
    VisioConnector -From queue -To archive -Kind Straight -FromSide Right -ToSide Left -EndArrow Triangle -StrokeColor '#C026D3'
    VisioConnector -From sql -To monitor -Kind Straight -FromSide Right -ToSide Left -EndArrow Triangle -StrokeColor '#E11D48'
}

Export-OfficeDocumentImage -Path $path -Page 1 -Format Svg -OutputPath $svgPath | Out-Null
Export-OfficeDocumentImage -Path $path -Page 1 -Format Png -OutputPath $pngPath | Out-Null

if ($Open) {
    Invoke-Item $svgPath
}

[pscustomobject]@{
    Name = 'Service architecture map'
    Vsdx = $path
    Svg  = $svgPath
    Png  = $pngPath
}
