param(
    [string] $OutputDirectory = (Join-Path $PSScriptRoot '..\Sources\OfficeIMO.Core')
)

# Chart value types belong to the shared chart contract, so they live in the OfficeIMO namespace
# next to OfficeChartSnapshot and OfficeChartStyle. Drawing primitives stay in OfficeIMO.Drawing.
$outputs = @(
    [pscustomobject]@{
        Namespace = 'OfficeIMO'
        FileName = 'OfficeChartOpenXmlValueTypes.Generated.cs'
        Types = @(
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
        )
    }
    [pscustomobject]@{
        Namespace = 'OfficeIMO.Drawing'
        FileName = 'OfficeOpenXmlValueTypes.Generated.cs'
        Types = @(
            'OfficeLineMarkerKind'
            'OfficeLineMarkerSize'
            'OfficeDrawingTextDirection'
            'OfficePresetShapeType'
            'OfficePresetPatternType'
        )
    }
)

foreach ($output in $outputs) {
    & (Join-Path $PSScriptRoot 'Generate-OpenXmlValueTypes.ps1') `
        -Types $output.Types `
        -Namespace $output.Namespace `
        -ExtensionClassName 'OfficeOpenXmlValueTypeExtensions' `
        -OutputPath (Join-Path $OutputDirectory $output.FileName) `
        -GeneratorName 'Build/Generate-CoreOpenXmlValueTypes.ps1' `
        -SkipMappings
}
