using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using PdfCore = OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable)]
    public void SaveAsPdf_MergeFragmentsAcceptAuthoredFractionalRowHeights(ExcelPdfWorksheetLayoutMode layout) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        sheet.Cell(1, 1).Value("Start"); sheet.Cell(2, 1).Value("Merged"); sheet.Cell(4, 4).Value("End");
        sheet.Range("A2:A3").Merge(); sheet.RowHeight(2, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(15.1))); sheet.RowHeight(3, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(15.2)));
        sheet.PageSetup.PrintArea = "A1:D4"; sheet.AddManualRowPageBreak(2);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false, HeaderRowCount = 0, WorksheetLayout = layout,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(700),OfficeIMO.OfficeLength.Points(500)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(20))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.DoesNotContain("Merged", pdf.GetPage(1).Text);
        Assert.Contains("Merged", pdf.GetPage(2).Text);
    }

    [Theory]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas, false)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable, false)]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas, true)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable, true)]
    public void SaveAsPdf_ImageBearingMergeRetainsItsImageAcrossPageBreaks(ExcelPdfWorksheetLayoutMode layout, bool horizontal) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        for (int row = 1; row <= 4; row++) sheet.RowHeight(row, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(36)));
        for (int column = 1; column <= 4; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(15));
        sheet.Cell(1, 1).Value("Start"); sheet.Cell(2, 1).Value("Merged"); sheet.Cell(4, 4).Value("End");
        sheet.Range(horizontal ? "A2:B2" : "A2:A3").Merge();
        sheet.AddImage(2, 1, CreateMinimalRgbPng(), new OfficeIMO.Excel.ExcelImageOptions {
            ContentType = "image/png",
            Width = OfficeIMO.OfficeLength.Pixels(24),
            Height = OfficeIMO.OfficeLength.Pixels(16)
        });
        sheet.PageSetup.PrintArea = "A1:D4";
        if (horizontal) sheet.AddManualColumnPageBreak(1); else sheet.AddManualRowPageBreak(2);
        byte[] bytes = document.ToPdf(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false, HeaderRowCount = 0, WorksheetLayout = layout,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(700),OfficeIMO.OfficeLength.Points(500)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(20))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Single(PdfCore.PdfImageExtractor.ExtractImagePlacements(bytes));
        Assert.Contains("Merged", string.Concat(pdf.GetPages().Select(page => page.Text)));
    }
}
