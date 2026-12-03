param(
    [string] $OutputPath = (Join-Path $PSScriptRoot '..\OfficeIMO.PowerPoint\PowerPointOpenXmlValueTypes.Generated.cs')
)

$types = @(
    'PowerPointChartGrouping'
    'PowerPointLineEndLength'
    'PowerPointLineEndWidth'
    'PowerPointLineDashStyle'
    'PowerPointRectangleAlignment'
    'PowerPointTextAlignment'
    'PowerPointTextVerticalAlignment'
    'PowerPointNumberingScheme'
    'PowerPointUnderlineStyle'
    'PowerPointTextDirection'
    'PowerPointAnimationCommand'
    'PowerPointPlaceholderDirection'
    'PowerPointOleFollowColorScheme'
    'PowerPointPlaceholderSize'
    'PowerPointPlaceholderType'
    'PowerPointSlideSizeType'
)

$sharedTypes = @(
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
    -EmitTokenParsers `
    -TokenOnlyTypes (@($types) + @($sharedTypes))
