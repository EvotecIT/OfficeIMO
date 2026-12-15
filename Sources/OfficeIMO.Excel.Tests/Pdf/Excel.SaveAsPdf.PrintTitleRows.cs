using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using PdfCore = OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData(ExcelPageOrder.DownThenOver)]
    [InlineData(ExcelPageOrder.OverThenDown)]
    public void SaveAsPdf_TitleOnlyManualPageKeepsItsSourceOrder(ExcelPageOrder pageOrder) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        for (int row = 1; row <= 8; row++) sheet.Cell(row, 1).Value("Row" + row.ToString("D3"));
        sheet.PageSetup.PrintArea = "A1:A8";
        sheet.PageSetup.PrintTitles(firstRow: 3, lastRow: 4, firstColumn: null, lastColumn: null);
        sheet.PageSetup.PageOrder = pageOrder;
        sheet.AddManualRowPageBreak(2); sheet.AddManualRowPageBreak(4);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(700),OfficeIMO.OfficeLength.Points(500)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(20))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(3, pdf.NumberOfPages);
        // Only the print-title rows repeat; row 1 is ordinary data, as in a spreadsheet printout.
        Assert.Equal("Row001Row002", pdf.GetPage(1).Text);
        Assert.Equal("Row003Row004", pdf.GetPage(2).Text);
        Assert.Equal("Row003Row004Row005Row006Row007Row008", pdf.GetPage(3).Text);
    }

    [Theory]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas, 2)]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas, 3)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable, 2)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable, 3)]
    public void SaveAsPdf_MiddleTitleRowsRepeatOnlyAfterTheirFirstOccurrence(ExcelPdfWorksheetLayoutMode layout, int firstBreak) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        for (int row = 1; row <= 8; row++) sheet.Cell(row, 1).Value("Row" + row.ToString("D3"));
        sheet.PageSetup.PrintArea = "A1:B8";
        sheet.PageSetup.PrintTitles(firstRow: 3, lastRow: 4, firstColumn: null, lastColumn: null);
        sheet.AddManualRowPageBreak(firstBreak); sheet.AddManualRowPageBreak(6);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false, HeaderRowCount = 0, WorksheetLayout = layout,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(700),OfficeIMO.OfficeLength.Points(500)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(20))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(3, pdf.NumberOfPages);
        Assert.DoesNotContain("Row004", pdf.GetPage(1).Text);
        if (firstBreak == 2) Assert.DoesNotContain("Row003", pdf.GetPage(1).Text);
        else Assert.Contains("Row003", pdf.GetPage(1).Text);
        foreach (int page in new[] { 2, 3 }) {
            Assert.Contains("Row003", pdf.GetPage(page).Text);
            Assert.Contains("Row004", pdf.GetPage(page).Text);
            Assert.DoesNotContain("Row001", pdf.GetPage(page).Text);
        }
        Assert.Contains("Row005", pdf.GetPage(2).Text);
        Assert.DoesNotContain("Row007", pdf.GetPage(2).Text);
        Assert.Contains("Row007", pdf.GetPage(3).Text);
    }

    [Theory]
    [InlineData(true, 0, 6)]
    [InlineData(false, 0, 5)]
    [InlineData(true, 3, 3)]
    public void SaveAsPdf_CanvasRepeatsMiddleTitleRowsAcrossAutomaticPages(bool repeatTitles, int fitPages, int expectedPages) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        for (int row = 1; row <= 26; row++) {
            sheet.Cell(row, 1).Value("Row" + row.ToString("D3")); sheet.RowHeight(row, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(30D)));
        }
        sheet.PageSetup.PrintArea = "A1:A26";
        sheet.PageSetup.PrintTitles(firstRow: 3, lastRow: 4, firstColumn: null, lastColumn: null);
        if (fitPages > 0) { sheet.PageSetup.FitToWidth = 0; sheet.PageSetup.FitToHeight = (uint)fitPages; }
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false,
            HeaderRowCount = 0,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(220)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(20)),
            WorksheetFeatures = (repeatTitles ? ExcelPdfWorksheetFeatures.All | ExcelPdfWorksheetFeatures.PrintTitleRows : ExcelPdfWorksheetFeatures.All & ~ExcelPdfWorksheetFeatures.PrintTitleRows)
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(expectedPages, pdf.NumberOfPages);
        Assert.StartsWith("Row001", pdf.GetPage(1).Text);
        for (int page = 2; page <= expectedPages; page++) {
            if (repeatTitles) Assert.StartsWith("Row003Row004", pdf.GetPage(page).Text);
            else Assert.DoesNotContain("Row003", pdf.GetPage(page).Text);
            if (repeatTitles && fitPages == 0) Assert.Contains("Row" + (7 + (page - 2) * 4).ToString("D3"), pdf.GetPage(page).Text);
        }
        string text = string.Join(" ", pdf.GetPages().Select(page => page.Text));
        for (int row = 1; row <= 26; row++) Assert.Contains("Row" + row.ToString("D3"), text);
        Assert.Contains("Row026", pdf.GetPage(expectedPages).Text);
    }
}
