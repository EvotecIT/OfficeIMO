param(
    [string] $OutputDirectory = (Join-Path $PSScriptRoot '..\..\Artefacts\Examples\Visio'),
    [switch] $Open
)

$ErrorActionPreference = 'Stop'

Import-Module PSWriteOffice -ErrorAction Stop

$null = New-Item -Path $OutputDirectory -ItemType Directory -Force
$path = Join-Path $OutputDirectory 'Example-Visio-NetworkTopology.vsdx'
$svgPath = Join-Path $OutputDirectory 'Example-Visio-NetworkTopology.svg'
$pngPath = Join-Path $OutputDirectory 'Example-Visio-NetworkTopology.png'

New-OfficeVisio -Path $path -Title 'Branch office topology' -Author 'PSWriteOffice' -Width 11in -Height 7in -UseMastersByDefault -RequestRecalcOnOpen {
    Import-OfficeVisioStencilCatalog -BuiltIn Network -Name Net -Default
    Import-OfficeVisioStencilCatalog -BuiltIn Infrastructure -Name Infra

    VisioTextBox 'Branch office network' -Left 3.25in -Top 0.44in -Width 4.5in -Height 0.42in -FillColor '#FFFFFF' -StrokeColor '#FFFFFF'
    VisioTextBox 'Zones, devices, and traffic paths from the OfficeIMO network stencil catalog.' -Left 2.3in -Top 0.88in -Width 6.4in -Height 0.28in -FillColor '#FFFFFF' -StrokeColor '#FFFFFF'

    VisioShape -Key wanZone -Left 0.425in -Top 1.75in -Width 2.45in -Height 4.1in -FillColor '#EFF6FF' -StrokeColor '#93C5FD'
    VisioShape -Key lanZone -Left 3.2in -Top 1.75in -Width 4.1in -Height 4.1in -FillColor '#F0FDFA' -StrokeColor '#5EEAD4'
    VisioShape -Key serviceZone -Left 8.1in -Top 1.75in -Width 2.2in -Height 4.1in -FillColor '#FDF2F8' -StrokeColor '#F9A8D4'
    VisioTextBox 'WAN' -Left 0.9in -Top 1.91in -Width 1.5in -Height 0.28in -FillColor '#EFF6FF' -StrokeColor '#EFF6FF'
    VisioTextBox 'LAN' -Left 4.5in -Top 1.91in -Width 1.5in -Height 0.28in -FillColor '#F0FDFA' -StrokeColor '#F0FDFA'
    VisioTextBox 'Services' -Left 8.45in -Top 1.91in -Width 1.5in -Height 0.28in -FillColor '#FDF2F8' -StrokeColor '#FDF2F8'

    VisioStencilShape -Catalog Net -Stencil internet -Key internet -Text 'Internet' -Left 0.375in -Top 3.075in -FillColor '#DBEAFE' -StrokeColor '#2563EB'
    VisioStencilShape -Catalog Net -Stencil firewall -Key firewall -Text 'Firewall' -Left 1.875in -Top 3.05in -FillColor '#FEF3C7' -StrokeColor '#D97706'
    VisioStencilShape -Catalog Net -Stencil switch -Key core -Text 'Core switch' -Left 3.625in -Top 3.225in -FillColor '#CCFBF1' -StrokeColor '#0D9488'
    VisioStencilShape -Catalog Net -Stencil wireless -Key wifi -Text 'Wi-Fi' -Left 3.975in -Top 4.675in -FillColor '#E0F2FE' -StrokeColor '#0284C7'
    VisioStencilShape -Catalog Net -Stencil workstation -Key endpoints -Text 'Endpoints' -Left 5.525in -Top 4.725in -FillColor '#DCFCE7' -StrokeColor '#16A34A'
    VisioStencilShape -Catalog Infra -Stencil server -Key app -Text 'App host' -Left 6.325in -Top 2.21in -FillColor '#EDE9FE' -StrokeColor '#7C3AED'
    VisioStencilShape -Catalog Infra -Stencil storage-array -Key nas -Text 'NAS' -Left 8.625in -Top 2.225in -FillColor '#FAE8FF' -StrokeColor '#C026D3'
    VisioStencilShape -Catalog Net -Stencil printer -Key printer -Text 'Printer' -Left 5.525in -Top 3.125in -FillColor '#F8FAFC' -StrokeColor '#64748B'

    VisioConnector -From internet -To firewall -Kind Straight -FromSide Right -ToSide Left -EndArrow Triangle -StrokeColor '#2563EB'
    VisioConnector -From firewall -To core -Kind Straight -FromSide Right -ToSide Left -EndArrow Triangle -Label 'filtered' -StrokeColor '#D97706'
    VisioConnector -From core -To wifi -Kind Straight -FromSide Bottom -ToSide Top -EndArrow Triangle -StrokeColor '#0284C7'
    VisioConnector -From wifi -To endpoints -Kind Straight -FromSide Right -ToSide Left -EndArrow Triangle -Label '802.1x' -StrokeColor '#16A34A'
    VisioConnector -From core -To printer -Kind Straight -FromSide Right -ToSide Left -EndArrow Triangle -StrokeColor '#64748B'
    VisioConnector -From core -To app -Kind Straight -FromSide Right -ToSide Left -EndArrow Triangle -Label 'VLAN 20' -StrokeColor '#7C3AED'
    VisioConnector -From app -To nas -Kind Straight -FromSide Right -ToSide Left -EndArrow Triangle -Label 'backup' -StrokeColor '#C026D3'
}

Export-OfficeDocumentImage -Path $path -Page 1 -Format Svg -OutputPath $svgPath | Out-Null
Export-OfficeDocumentImage -Path $path -Page 1 -Format Png -OutputPath $pngPath | Out-Null

if ($Open) {
    Invoke-Item $svgPath
}

[pscustomobject]@{
    Name = 'Branch office topology'
    Vsdx = $path
    Svg  = $svgPath
    Png  = $pngPath
}
