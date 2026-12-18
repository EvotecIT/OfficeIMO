param(
    [string] $OutputPath = (Join-Path $PSScriptRoot '..\Sources\OfficeIMO.Excel\ExcelOpenXmlValueTypes.Generated.cs')
)

$types = @(
    'ExcelSparklineType'
    'ExcelBorderStyle'
    'ExcelPatternType'
    'ExcelPane'
    'ExcelCellValueType'
    'ExcelConditionalFormatType'
    'ExcelConditionalFormattingOperator'
    'ExcelPivotDataFunction'
    'ExcelDataValidationErrorStyle'
    'ExcelDataValidationOperator'
    'ExcelDataValidationType'
    'ExcelPivotFieldSort'
    'ExcelPivotGroupBy'
    'ExcelHorizontalAlignment'
    'ExcelIconSet'
    'ExcelPivotFilterType'
    'ExcelPivotTableAxis'
    'ExcelPivotShowDataAs'
    'ExcelConditionalTimePeriod'
    'ExcelConditionalFormatThresholdType'
    'ExcelDataBarDirection'
    'ExcelDataBarAxisPosition'
    'ExcelTableTotalsFunction'
    'ExcelVerticalAlignment'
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
    'OfficePresetShapeType'
    'OfficePresetPatternType'
    'OfficeLineMarkerKind'
)

& (Join-Path $PSScriptRoot 'Generate-OpenXmlValueTypes.ps1') `
    -Types $types `
    -SharedTypes $sharedTypes `
    -Namespace 'OfficeIMO.Excel' `
    -ExtensionClassName 'ExcelOpenXmlValueTypeExtensions' `
    -OutputPath $OutputPath `
    -GeneratorName 'Build/Generate-ExcelOpenXmlValueTypes.ps1' `
    -EmitTokenParsers `
    -MarkupKind 'spreadsheet'
