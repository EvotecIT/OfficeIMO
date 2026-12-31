namespace OfficeIMO.Excel.OpenXml;

/// <summary>
/// The ids of the Office extensions in workbook parts. Excel compares them by case and ignores, or refuses, content under
/// an id in other letters, so each is spelled as Excel writes it. The published format documents show some in capitals.
/// Compare ids read from a file without regard to case.
/// </summary>
internal static class ExcelExtensionUris {
    internal const string PivotCacheId = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}";
    internal const string PivotCacheVersionInfo = "{9F748A41-CAEA-4470-BF7A-CE61E8FFA7F9}";
    internal const string PivotCacheDataSourceClean = "{F4336242-56EE-4DD3-A5F7-E900642BF6E9}";
    internal const string PivotTable2010 = "{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}";
    internal const string PivotTableDefaults = "{747A6164-185A-40DC-8AA5-F01512510D54}";
    internal const string PivotField2010 = "{2946ED86-A175-432a-8AC1-64E0C546D7DE}";
    internal const string PivotDataField2010 = "{E15A36E0-9728-4e99-A89B-3F7291B0FE68}";
    internal const string PivotDataField2013 = "{FABC7310-3BB5-11E1-824E-6D434824019B}";
    internal const string PivotFilterWholeDay = "{0605FD5F-26C8-4aeb-8148-2DB25E43C511}";
    internal const string WorkbookSlicerCaches = "{BBE1A952-AA13-448e-AADC-164F8A28A991}";
    internal const string WorkbookTableSlicerCaches = "{46BE6895-7355-4a93-B00E-2C351335B9C9}";
    internal const string WorkbookTimelineCaches = "{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}";
    internal const string WorksheetSlicers = "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}";
    internal const string WorksheetTableSlicers = "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}";
    internal const string WorksheetTimelines = "{7E03D99C-DC04-49d9-9315-930204A7B6E9}";
    internal const string TableSlicerCache = "{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}";
    internal const string ConditionalFormatting = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";
    internal const string ConditionalFormattingLink = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}";
    internal const string DataValidation = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}";
    internal const string Sparklines = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";
    internal const string IgnoredErrors = "{01252117-D84E-4E92-8308-4BE1C098FCBB}";
    internal const string WebExtensions = "{F7C9EE02-42E1-4005-9D12-6889AFFD525C}";
    internal const string RichValue = "{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}";
    internal const string DynamicArray = "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}";
    internal const string CompatibilityVersion = "{D14903EA-33C4-47F7-8F05-3474C54BE107}";
    internal const string TableAltText = "{504A1905-F514-4f6f-8877-14C23A59335A}";
    internal const string PivotChartOptions = "{781A3756-C4B2-4CAC-9D66-4F8BD8637D16}";
    internal const string ChartUniqueId = "{C3380CC4-5D6E-409C-BE32-E72D297353CC}";
    internal const string ChartDataLabelText = "{CE6537A1-D6FC-4F65-9D91-7224C49458BB}";
    internal const string ChartFilteredData = "{02D57815-91ED-43cb-92C2-25804820EDAC}";
    internal const string DrawingDecorative = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}";
}
