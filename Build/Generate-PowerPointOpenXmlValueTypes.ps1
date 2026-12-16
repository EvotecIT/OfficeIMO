param(
    [string] $OutputPath = (Join-Path $PSScriptRoot '..\Sources\OfficeIMO.PowerPoint\PowerPointOpenXmlValueTypes.Generated.cs')
)

$types = @(
    'PowerPointChartGrouping'
    'PowerPointRectangleAlignment'
    'PowerPointTextAlignment'
    'PowerPointNumberingScheme'
    'PowerPointUnderlineStyle'
    'PowerPointAnimationCommand'
    'PowerPointPlaceholderDirection'
    'PowerPointOleFollowColorScheme'
    'PowerPointPlaceholderSize'
    'PowerPointPlaceholderType'
    'PowerPointSlideSizeType'
)

$sharedTypes = @(
    'OfficeTextVerticalAlignment'
    'OfficeChartDisplayUnit'
    'OfficeChartAxisCrossBetween'
    'OfficeChartAxisCrossingPosition'
    'OfficeChartDataLabelPosition'
    'OfficeChartLegendPosition'
    'OfficeChartMarkerShape'
    'OfficeChartAxisTickLabelPosition'
    'OfficeChartTrendlineType'
    'OfficeLineMarkerKind'
    'OfficePresetShapeType'
    'OfficePresetPatternType'
    'OfficeLineMarkerSize'
    'OfficeDrawingTextDirection'
)

& (Join-Path $PSScriptRoot 'Generate-OpenXmlValueTypes.ps1') `
    -Types $types `
    -SharedTypes $sharedTypes `
    -InternalTypes @('PowerPointTextAlignment', 'PowerPointUnderlineStyle') `
    -Namespace 'OfficeIMO.PowerPoint' `
    -ExtensionClassName 'PowerPointOpenXmlValueTypeExtensions' `
    -OutputPath $OutputPath `
    -GeneratorName 'Build/Generate-PowerPointOpenXmlValueTypes.ps1' `
    -EmitTokenParsers
