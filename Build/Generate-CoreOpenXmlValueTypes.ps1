param(
    [string] $OutputPath = (Join-Path $PSScriptRoot '..\Sources\OfficeIMO.Core\OfficeOpenXmlValueTypes.Generated.cs')
)

$types = @(
    'OfficeChartDisplayUnit'
    'OfficeChartAxisCrossBetween'
    'OfficeChartAxisCrossingPosition'
    'OfficeChartDataLabelPosition'
    'OfficeChartBlankDisplay'
    'OfficeChartLayoutMode'
    'OfficeChartLayoutTarget'
    'OfficeChartLegendPosition'
    'OfficeChartMarkerShape'
    'OfficeChartAxisTickLabelPosition'
    'OfficeChartTrendlineType'
    'OfficeLineMarkerKind'
    'OfficePresetShapeType'
    'OfficePresetPatternType'
)

& (Join-Path $PSScriptRoot 'Generate-OpenXmlValueTypes.ps1') `
    -Types $types `
    -Namespace 'OfficeIMO.Drawing' `
    -ExtensionClassName 'OfficeOpenXmlValueTypeExtensions' `
    -OutputPath $OutputPath `
    -GeneratorName 'Build/Generate-CoreOpenXmlValueTypes.ps1' `
    -SkipMappings
