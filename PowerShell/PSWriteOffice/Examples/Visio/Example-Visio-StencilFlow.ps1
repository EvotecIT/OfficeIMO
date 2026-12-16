param(
    [string] $OutputDirectory = (Join-Path $PSScriptRoot '..\..\Artefacts\Examples\Visio'),
    [switch] $Open
)

$ErrorActionPreference = 'Stop'

Import-Module PSWriteOffice -ErrorAction Stop

$null = New-Item -Path $OutputDirectory -ItemType Directory -Force
$path = Join-Path $OutputDirectory 'Example-Visio-StencilFlow.vsdx'
$svgPath = Join-Path $OutputDirectory 'Example-Visio-StencilFlow.svg'
$pngPath = Join-Path $OutputDirectory 'Example-Visio-StencilFlow.png'

New-OfficeVisio -Path $path -Title 'Customer onboarding flow' -Author 'PSWriteOffice' -Width 11in -Height 8.5in -UseMastersByDefault -RequestRecalcOnOpen {
    Import-OfficeVisioStencilCatalog -BuiltIn Flowchart -Name Flow -Default

    VisioTextBox 'Customer onboarding' -Left 2.9in -Top 0.74in -Width 5.2in -Height 0.42in -FillColor '#FFFFFF' -StrokeColor '#FFFFFF'
    VisioTextBox 'A compact, editable flowchart generated from PowerShell and OfficeIMO stencils.' -Left 2.3in -Top 1.26in -Width 6.4in -Height 0.32in -FillColor '#FFFFFF' -StrokeColor '#FFFFFF'

    VisioShape -Key laneA -Left 0.55in -Top 2.25in -Width 3.6in -Height 4.2in -FillColor '#EFF6FF' -StrokeColor '#BFDBFE'
    VisioShape -Key laneB -Left 4.65in -Top 2.25in -Width 4.6in -Height 4.2in -FillColor '#F0FDFA' -StrokeColor '#99F6E4'
    VisioTextBox 'Intake' -Left 0.95in -Top 2.29in -Width 2.8in -Height 0.32in -FillColor '#EFF6FF' -StrokeColor '#EFF6FF'
    VisioTextBox 'Automation' -Left 5.35in -Top 2.29in -Width 3.2in -Height 0.32in -FillColor '#F0FDFA' -StrokeColor '#F0FDFA'

    VisioStencilShape -Catalog Flow -Stencil start -Key start -Text 'Request' -Left 0in -Top 3.15in -FillColor '#DBEAFE' -StrokeColor '#2563EB'
    VisioStencilShape -Catalog Flow -Stencil process -Key validate -Text 'Validate profile' -Left 1.8in -Top 3.1in -FillColor '#E0F2FE' -StrokeColor '#0284C7'
    VisioStencilShape -Catalog Flow -Stencil decision -Key decision -Text 'Complete?' -Left 4.425in -Top 3.075in -Width 1.45in -Height 1.05in -FillColor '#FEF3C7' -StrokeColor '#D97706'
    VisioStencilShape -Catalog Flow -Stencil process -Key provision -Text 'Provision access' -Left 6.15in -Top 2.35in -FillColor '#DCFCE7' -StrokeColor '#16A34A'
    VisioStencilShape -Catalog Flow -Stencil data -Key packet -Text 'Welcome packet' -Left 8.35in -Top 2.35in -FillColor '#F5F3FF' -StrokeColor '#7C3AED'
    VisioStencilShape -Catalog Flow -Stencil process -Key rework -Text 'Collect missing data' -Left 3.95in -Top 4.85in -FillColor '#FFE4E6' -StrokeColor '#E11D48'
    VisioStencilShape -Catalog Flow -Stencil end -Key done -Text 'Active customer' -Left 8.45in -Top 4.9in -FillColor '#CCFBF1' -StrokeColor '#0F766E'

    VisioConnector -From start -To validate -Kind Straight -FromSide Right -ToSide Left -EndArrow Triangle -StrokeColor '#2563EB'
    VisioConnector -From validate -To decision -Kind Straight -FromSide Right -ToSide Left -EndArrow Triangle -StrokeColor '#2563EB'
    VisioConnector -From decision -To provision -Kind Straight -FromSide Right -ToSide Left -EndArrow Triangle -Label 'yes' -StrokeColor '#16A34A'
    VisioConnector -From provision -To packet -Kind Straight -FromSide Right -ToSide Left -EndArrow Triangle -StrokeColor '#16A34A'
    VisioConnector -From packet -To done -Kind Straight -FromSide Bottom -ToSide Top -EndArrow Triangle -StrokeColor '#0F766E'
    VisioConnector -From decision -To rework -Kind Straight -FromSide Bottom -ToSide Top -EndArrow Triangle -Label 'no' -StrokeColor '#E11D48'
    VisioConnector -From rework -To validate -Kind Straight -FromSide Left -ToSide Bottom -EndArrow Triangle -StrokeColor '#E11D48'
}

Export-OfficeDocumentImage -Path $path -Page 1 -Format Svg -OutputPath $svgPath | Out-Null
Export-OfficeDocumentImage -Path $path -Page 1 -Format Png -OutputPath $pngPath | Out-Null

if ($Open) {
    Invoke-Item $svgPath
}

[pscustomobject]@{
    Name = 'Customer onboarding flow'
    Vsdx = $path
    Svg  = $svgPath
    Png  = $pngPath
}
