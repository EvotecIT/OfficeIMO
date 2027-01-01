using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Fact]
    public void SaveAsPdf_FitsRetainedBannerBeforeChoosingRowBreaks() {
        string path = Path.Combine(_directoryWithFiles, "FitDrawingBounds.xlsx");
        using var workbook = ExcelDocument.Create(path, new ExcelCreateOptions { FirstSheetName = "Banner" });
        var sheet = workbook.Sheets[0];
        sheet.Cell(1, 1).Value("Banner");
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(12));
        sheet.ColumnWidth(2, ExcelColumnWidth.Characters(12));
        for (int row = 1; row <= 10; row++) {
            sheet.Cell(row, 2).Value("Row" + row);
            sheet.RowHeight(row, OfficeIMO.OfficeLength.Points(30));
        }
        sheet.AddImage(1, 1, CreateMinimalRgbPng(), new OfficeIMO.Excel.ExcelImageOptions {
            ContentType = "image/png",
            Width = OfficeIMO.OfficeLength.Pixels(800),
            Height = OfficeIMO.OfficeLength.Pixels(16)
        });
        sheet.PageSetup.FitToWidth = 1; sheet.PageSetup.FitToHeight = 0;
        workbook.Save();
        using var pdf = PdfPigDocument.Open(workbook.ToPdf(new ExcelPdfExportOptions {
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(400),OfficeIMO.OfficeLength.Points(300)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(20))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.Contains("Row10", pdf.GetPage(1).Text);
        Assert.InRange(FindWordStartY(pdf.GetPage(1), "Row1") - FindWordStartY(pdf.GetPage(1), "Row10"), 162D * PrintedRowScale - 0.1D, 162D * PrintedRowScale + 0.1D);
    }
}
