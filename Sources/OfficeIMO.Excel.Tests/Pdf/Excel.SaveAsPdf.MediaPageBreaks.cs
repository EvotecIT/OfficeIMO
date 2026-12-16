using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData(false, 0)]
    [InlineData(false, 1)]
    [InlineData(false, 2)]
    [InlineData(true, 0)]
    [InlineData(true, 1)]
    [InlineData(true, 2)]
    public void SaveAsPdf_ManualBreaksSeparateChartsOutsideThePopulatedCells(bool columnBreak, int cellPosition) {
        using ExcelDocument workbook = ExcelDocument.Create();
        ExcelSheet sheet = workbook.AddSheet("Charts");
        var data = new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 1D, 2D }) });
        sheet.AddChart(OfficeChartType.ColumnClustered, data, new ExcelChartOptions { Row = 2, Column = 2, Width = OfficeLength.Pixels(240), Height = OfficeLength.Pixels(180), Title = "FirstChart" });
        sheet.AddChart(OfficeChartType.ColumnClustered, data, new ExcelChartOptions { Row = columnBreak ? 2 : 22, Column = columnBreak ? 22 : 2, Width = OfficeLength.Pixels(240), Height = OfficeLength.Pixels(180), Title = "SecondChart" });
        if (cellPosition == 1) sheet.Cell(1, 1).Value("EarlyCell");
        if (cellPosition == 2) sheet.Cell(columnBreak ? 2 : 31, columnBreak ? 31 : 2).Value("LateCell");
        sheet.PageSetup.FitToWidth = columnBreak ? 0U : 1U; sheet.PageSetup.FitToHeight = columnBreak ? 1U : 0U;
        if (columnBreak) sheet.AddManualColumnPageBreak(21);
        else sheet.AddManualRowPageBreak(21);
        using var package = new MemoryStream(workbook.ToBytes());
        using ExcelDocument loaded = ExcelDocument.Load(package);
        Assert.Equal(new[] { 21 }, columnBreak
            ? loaded.Sheets[0].GetManualColumnPageBreaks() : loaded.Sheets[0].GetManualRowPageBreaks());
        using PdfCore.PdfDocument converted = loaded.ToPdf(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false, HeaderRowCount = 0,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeLength.Points(2000), OfficeLength.Points(800)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeLength.Points(20))
        });
        using PdfPigDocument pdf = PdfPigDocument.Open(converted.ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("FirstChart", pdf.GetPage(1).Text);
        Assert.DoesNotContain("SecondChart", pdf.GetPage(1).Text);
        Assert.Contains("SecondChart", pdf.GetPage(2).Text);
        Assert.DoesNotContain("FirstChart", pdf.GetPage(2).Text);
        if (cellPosition == 1) Assert.Contains("EarlyCell", pdf.GetPage(1).Text);
        if (cellPosition == 2) Assert.Contains("LateCell", pdf.GetPage(2).Text);
    }
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_CompactLeadingChartStaysWhole(bool fit) {
        using ExcelDocument workbook = ExcelDocument.Create();
        ExcelSheet sheet = workbook.AddSheet("Compact");
        sheet.Cell(5, 1).Value("Anchor");
        sheet.AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A", "B" },
            new[] { new OfficeSeries("Values", new[] { 1D, 2D }) }), new ExcelChartOptions { Row = 2, Column = 2, Width = OfficeLength.Pixels(240), Height = OfficeLength.Pixels(180), Title = "CompactChart" });
        sheet.PageSetup.FitToWidth = fit ? 1U : 0U; sheet.PageSetup.FitToHeight = fit ? 1U : 0U;
        using PdfCore.PdfDocument converted = workbook.ToPdf(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false, HeaderRowCount = 0,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeLength.Points(2000), OfficeLength.Points(800)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeLength.Points(20))
        });
        using PdfPigDocument pdf = PdfPigDocument.Open(converted.ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.Contains("CompactChart", pdf.GetPage(1).Text);
        Assert.Contains("Anchor", pdf.GetPage(1).Text);
    }

    [Theory]
    [InlineData(ExcelPageOrder.OverThenDown, false)]
    [InlineData(ExcelPageOrder.DownThenOver, false)]
    [InlineData(ExcelPageOrder.OverThenDown, true)]
    [InlineData(ExcelPageOrder.DownThenOver, true)]
    public void SaveAsPdf_OrdersCellChunksAndMediaTilesTogether(ExcelPageOrder order, bool titles) {
        using ExcelDocument workbook = ExcelDocument.Create();
        ExcelSheet sheet = workbook.AddSheet("Order");
        sheet.Cell(1, 1).Value("LeftCell"); sheet.Cell(1, 2).Value("RightCell");
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(70)); sheet.ColumnWidth(2, ExcelColumnWidth.Characters(70));
        var data = new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 1D, 2D }) });
        sheet.AddChart(OfficeChartType.ColumnClustered, data, new ExcelChartOptions { Row = 2, Column = 1, Width = OfficeLength.Pixels(200), Height = OfficeLength.Pixels(180), Title = "TopLeft" });
        sheet.AddChart(OfficeChartType.ColumnClustered, data, new ExcelChartOptions { Row = 2, Column = 2, Width = OfficeLength.Pixels(200), Height = OfficeLength.Pixels(180), Title = "TopRight" });
        sheet.AddChart(OfficeChartType.ColumnClustered, data, new ExcelChartOptions { Row = 22, Column = 1, Width = OfficeLength.Pixels(200), Height = OfficeLength.Pixels(180), Title = "BottomLeft" });
        sheet.AddChart(OfficeChartType.ColumnClustered, data, new ExcelChartOptions { Row = 22, Column = 2, Width = OfficeLength.Pixels(200), Height = OfficeLength.Pixels(180), Title = "BottomRight" });
        if (titles) sheet.PageSetup.PrintTitles(firstRow: 1, lastRow: 1, firstColumn: 1, lastColumn: 1);
        sheet.AddManualColumnPageBreak(1); sheet.AddManualRowPageBreak(21);
        sheet.PageSetup.FitToWidth = 0U; sheet.PageSetup.FitToHeight = 0U; sheet.PageSetup.PageOrder = order;
        using PdfCore.PdfDocument converted = workbook.ToPdf(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false, HeaderRowCount = 0,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeLength.Points(titles ? 2000 : 500), OfficeLength.Points(800)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeLength.Points(20))
        });
        using PdfPigDocument pdf = PdfPigDocument.Open(converted.ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        string[] expected = order == ExcelPageOrder.OverThenDown
            ? new[] { "TopLeft", "TopRight", "BottomLeft", "BottomRight" }
            : new[] { "TopLeft", "BottomLeft", "TopRight", "BottomRight" };
        Assert.Equal(expected.Length, pdf.NumberOfPages);
        for (int index = 0; index < expected.Length; index++) {
            Assert.Contains(expected[index], pdf.GetPage(index + 1).Text);
            foreach (string other in expected.Where(title => title != expected[index])) Assert.DoesNotContain(other, pdf.GetPage(index + 1).Text);
        }
    }

}
