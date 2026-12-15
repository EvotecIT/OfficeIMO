param(
    [string] $OutputPath = (Join-Path $PSScriptRoot '..\Sources\OfficeIMO.PowerPoint\PowerPointOpenXmlValueTypes.Generated.cs')
)

$types = @(
    'PowerPointChartGrouping'
    'PowerPointLineEndLength'
    'PowerPointLineEndWidth'
    'PowerPointLineDashStyle'
    'PowerPointRectangleAlignment'
    'PowerPointTextAlignment'
    'PowerPointNumberingScheme'
    'PowerPointUnderlineStyle'
    'PowerPointTextDirection'
    'PowerPointAnimationCommand'
    'PowerPointPlaceholderDirection'
    'PowerPointOleFollowColorScheme'
    'PowerPointPlaceholderSize'
    'PowerPointPlaceholderType'
    'PowerPointSlideSizeType'
    'PowerPointPatternType'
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
)

& (Join-Path $PSScriptRoot 'Generate-OpenXmlValueTypes.ps1') `
    -Types $types `
    -SharedTypes $sharedTypes `
    -Namespace 'OfficeIMO.PowerPoint' `
    -ExtensionClassName 'PowerPointOpenXmlValueTypeExtensions' `
    -OutputPath $OutputPath `
    -GeneratorName 'Build/Generate-PowerPointOpenXmlValueTypes.ps1' `
    -EmitTokenParsers
