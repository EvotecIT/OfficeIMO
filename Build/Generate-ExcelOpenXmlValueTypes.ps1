param(
    [string] $OutputPath = (Join-Path $PSScriptRoot '..\OfficeIMO.Excel\ExcelOpenXmlValueTypes.Generated.cs'),
    [string] $SdkOutputPath = (Join-Path (Split-Path -Parent ([IO.Path]::GetFullPath($OutputPath))) 'OpenXmlSdk/ExcelValueTypes.OpenXmlSdkBridge.Generated.cs')
)

$types = @(
    'ExcelSparklineType'
    'ExcelBorderStyle'
    'ExcelCellValueType'
    'ExcelConditionalFormatType'
    'ExcelConditionalFormattingOperator'
    'ExcelPivotDataFunction'
    'ExcelDataValidationErrorStyle'
    'ExcelDataValidationOperator'
    'ExcelPivotFieldSort'
    'ExcelPivotGroupBy'
    'ExcelHorizontalAlignment'
    'ExcelIconSet'
    'ExcelPivotFilterType'
    'ExcelPivotTableAxis'
    'ExcelPivotShowDataAs'
    'ExcelConditionalTimePeriod'
    'ExcelTableTotalsFunction'
    'ExcelUnderlineStyle'
    'ExcelVerticalTextAlignment'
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
)

# Engine bridges still convert these to and from SDK values; drop entries as the bridge code goes.
$sdkTypeNames = [ordered]@{
    'ExcelSparklineType' = 'DocumentFormat.OpenXml.Office2010.Excel.SparklineTypeValues'
    'ExcelBorderStyle' = 'DocumentFormat.OpenXml.Spreadsheet.BorderStyleValues'
    'ExcelCellValueType' = 'DocumentFormat.OpenXml.Spreadsheet.CellValues'
    'ExcelConditionalFormatType' = 'DocumentFormat.OpenXml.Spreadsheet.ConditionalFormatValues'
    'ExcelConditionalFormattingOperator' = 'DocumentFormat.OpenXml.Spreadsheet.ConditionalFormattingOperatorValues'
    'ExcelPivotDataFunction' = 'DocumentFormat.OpenXml.Spreadsheet.DataConsolidateFunctionValues'
    'ExcelDataValidationErrorStyle' = 'DocumentFormat.OpenXml.Spreadsheet.DataValidationErrorStyleValues'
    'ExcelDataValidationOperator' = 'DocumentFormat.OpenXml.Spreadsheet.DataValidationOperatorValues'
    'ExcelPivotFieldSort' = 'DocumentFormat.OpenXml.Spreadsheet.FieldSortValues'
    'ExcelPivotGroupBy' = 'DocumentFormat.OpenXml.Spreadsheet.GroupByValues'
    'ExcelHorizontalAlignment' = 'DocumentFormat.OpenXml.Spreadsheet.HorizontalAlignmentValues'
    'ExcelIconSet' = 'DocumentFormat.OpenXml.Spreadsheet.IconSetValues'
    'ExcelPivotFilterType' = 'DocumentFormat.OpenXml.Spreadsheet.PivotFilterValues'
    'ExcelPivotTableAxis' = 'DocumentFormat.OpenXml.Spreadsheet.PivotTableAxisValues'
    'ExcelPivotShowDataAs' = 'DocumentFormat.OpenXml.Spreadsheet.ShowDataAsValues'
    'ExcelConditionalTimePeriod' = 'DocumentFormat.OpenXml.Spreadsheet.TimePeriodValues'
    'ExcelTableTotalsFunction' = 'DocumentFormat.OpenXml.Spreadsheet.TotalsRowFunctionValues'
    'ExcelUnderlineStyle' = 'DocumentFormat.OpenXml.Spreadsheet.UnderlineValues'
    'ExcelVerticalTextAlignment' = 'DocumentFormat.OpenXml.Spreadsheet.VerticalAlignmentRunValues'
    'ExcelVerticalAlignment' = 'DocumentFormat.OpenXml.Spreadsheet.VerticalAlignmentValues'
    'OfficeChartDisplayUnit' = 'DocumentFormat.OpenXml.Drawing.Charts.BuiltInUnitValues'
    'OfficeChartAxisCrossBetween' = 'DocumentFormat.OpenXml.Drawing.Charts.CrossBetweenValues'
    'OfficeChartAxisCrossingPosition' = 'DocumentFormat.OpenXml.Drawing.Charts.CrossesValues'
    'OfficeChartDataLabelPosition' = 'DocumentFormat.OpenXml.Drawing.Charts.DataLabelPositionValues'
    'OfficeChartLegendPosition' = 'DocumentFormat.OpenXml.Drawing.Charts.LegendPositionValues'
    'OfficeChartMarkerShape' = 'DocumentFormat.OpenXml.Drawing.Charts.MarkerStyleValues'
    'OfficeChartAxisTickLabelPosition' = 'DocumentFormat.OpenXml.Drawing.Charts.TickLabelPositionValues'
    'OfficeChartTrendlineType' = 'DocumentFormat.OpenXml.Drawing.Charts.TrendlineValues'
}

& (Join-Path $PSScriptRoot 'Generate-OpenXmlValueTypes.ps1') `
    -Types $types `
    -SharedTypes $sharedTypes `
    -Namespace 'OfficeIMO.Excel' `
    -ExtensionClassName 'ExcelOpenXmlValueTypeExtensions' `
    -OutputPath $OutputPath `
    -SdkTypeNames $sdkTypeNames `
    -GeneratorName 'Build/Generate-ExcelOpenXmlValueTypes.ps1' `
    -EmitTokenParsers `
    -SdkOutputPath $SdkOutputPath
