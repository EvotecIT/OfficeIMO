namespace OfficeIMO.Excel;

/// <summary>Office versions that understand the spreadsheet and drawing extensions used in workbook parts.</summary>
internal static class ExcelMarkupCompatibility {
    internal static OfficeOpenXmlFileFormatVersion? GetExtensionVersion(string uri) =>
        uri switch {
            "http://schemas.microsoft.com/office/excel/2006/main" => OfficeOpenXmlFileFormatVersion.Office2007,
            "http://schemas.microsoft.com/office/drawing/2010/main" or
            "http://schemas.microsoft.com/office/drawing/2010/slicer" or
            "http://schemas.microsoft.com/office/drawing/2007/8/2/chart" or
            "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" or
            "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" => OfficeOpenXmlFileFormatVersion.Office2010,
            "http://schemas.microsoft.com/office/drawing/2012/main" or
            "http://schemas.microsoft.com/office/drawing/2012/timeslicer" or
            "http://schemas.microsoft.com/office/drawing/2012/chart" or
            "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main" or
            "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac" => OfficeOpenXmlFileFormatVersion.Office2013,
            "http://schemas.microsoft.com/office/drawing/2014/main" or
            "http://schemas.microsoft.com/office/drawing/2014/chart" or
            "http://schemas.microsoft.com/office/drawing/2014/chart/ac" or
            "http://schemas.microsoft.com/office/spreadsheetml/2014/11/main" or
            "http://schemas.microsoft.com/office/spreadsheetml/2015/02/main" => OfficeOpenXmlFileFormatVersion.Office2016,
            "http://schemas.microsoft.com/office/drawing/2016/11/main" or
            "http://schemas.microsoft.com/office/drawing/2017/03/chart" or
            "http://schemas.microsoft.com/office/spreadsheetml/2016/01/main" or
            "http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout" => OfficeOpenXmlFileFormatVersion.Office2019,
            "http://schemas.microsoft.com/office/spreadsheetml/2018/08/main" or
            "http://schemas.microsoft.com/office/spreadsheetml/2020/pivotNov2020" => OfficeOpenXmlFileFormatVersion.Office2021,
            "http://schemas.microsoft.com/office/spreadsheetml/2022/pivotRichData" or
            "http://schemas.microsoft.com/office/spreadsheetml/2022/pivotVersionInfo" or
            "http://schemas.microsoft.com/office/spreadsheetml/2023/pivot2023Calculation" or
            "http://schemas.microsoft.com/office/spreadsheetml/2024/pivotAutoRefresh" or
            "http://schemas.microsoft.com/office/spreadsheetml/2024/pivotDynamicArrays" or
            "http://schemas.microsoft.com/office/spreadsheetml/2025/pivotDataSource" => OfficeOpenXmlFileFormatVersion.Microsoft365,
            _ => null
        };
}
