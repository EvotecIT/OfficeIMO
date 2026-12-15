using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using PdfCore = OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    public void SaveAsPdf_FutureTitleColumnsRetainBodyImagesAndCharts(int anchorColumn) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        for (int column = 1; column <= 6; column++) {
            sheet.Cell(1, column).Value("Column" + column);
            sheet.ColumnWidth(column, ExcelColumnWidth.Characters(10D));
        }
        sheet.AddImage(2, anchorColumn, CreateMinimalRgbPng(), new OfficeIMO.Excel.ExcelImageOptions {
            ContentType = "image/png",
            Width = OfficeIMO.OfficeLength.Pixels(24),
            Height = OfficeIMO.OfficeLength.Pixels(16)
        });
        sheet.AddChart(OfficeIMO.OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "One", "Two" }, new[] { new OfficeSeries("Values", new double[] { 1, 2 }) }), new OfficeIMO.Excel.ExcelChartOptions { Row = 3, Column = anchorColumn, Width = OfficeLength.Pixels(120), Height = OfficeLength.Pixels(80), Title = "RetainedChart" });
        sheet.PageSetup.PrintArea = "A1:F4";
        sheet.PageSetup.PrintTitles(firstRow: null, lastRow: null, firstColumn: 3, lastColumn: 3);
        sheet.AddManualColumnPageBreak(2);

        byte[] bytes = document.ToPdf(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false, HeaderRowCount = 0,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(700),OfficeIMO.OfficeLength.Points(500)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(20))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.DoesNotContain("Column3", pdf.GetPage(1).Text);
        Assert.Contains("Column3", pdf.GetPage(2).Text);
        Assert.Contains("RetainedChart", pdf.GetPage(1).Text);
        // A chart anchored in column B is wider than the column and, as in Excel, its right
        // part continues on the page that starts at column C.
        if (anchorColumn == 1) Assert.DoesNotContain("RetainedChart", pdf.GetPage(2).Text);
        PdfCore.PdfImagePlacement image = Assert.Single(PdfCore.PdfImageExtractor.ExtractImagePlacements(bytes));
        Assert.Equal(1, image.PageNumber);
        Assert.InRange(image.X, 20D, 100D);
        Assert.Equal(18D, image.Width, precision: 3);
    }

    [Fact]
    public void SaveAsPdf_TerminalMediaUsesDisplayedColumnsAndRealTrailingGap() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        for (int column = 1; column <= 15; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(10D));
        sheet.Cell(1, 1).Value("Title"); sheet.Cell(1, 12).Value("FinalBody");
        // M lies directly after the body; O additionally includes the real empty N column.
        sheet.AddImage(2, 13, CreateMinimalRgbPng(), new OfficeIMO.Excel.ExcelImageOptions {
            ContentType = "image/png",
            Width = OfficeIMO.OfficeLength.Pixels(24),
            Height = OfficeIMO.OfficeLength.Pixels(16)
        });
        sheet.AddImage(2, 15, CreateMinimalRgbPng(), new OfficeIMO.Excel.ExcelImageOptions {
            ContentType = "image/png",
            Width = OfficeIMO.OfficeLength.Pixels(24),
            Height = OfficeIMO.OfficeLength.Pixels(16)
        });
        sheet.PageSetup.PrintTitles(firstRow: null, lastRow: null, firstColumn: 1, lastColumn: 1);
        sheet.AddManualColumnPageBreak(10);

        byte[] bytes = document.ToPdf(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false, HeaderRowCount = 0,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(800),OfficeIMO.OfficeLength.Points(500)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(20))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Equal(2, pdf.NumberOfPages);
        PdfCore.PdfImagePlacement[] images = PdfCore.PdfImageExtractor.ExtractImagePlacements(bytes).OrderBy(image => image.X).ToArray();
        Assert.Equal(2, images.Length);
        Assert.All(images, image => Assert.Equal(2, image.PageNumber));
        Assert.InRange(images[0].X, 150D, 220D);
        Assert.InRange(images[1].X - images[0].X, 100D, 120D);
        Assert.All(images, image => Assert.Equal(18D, image.Width, precision: 3));
    }
}
