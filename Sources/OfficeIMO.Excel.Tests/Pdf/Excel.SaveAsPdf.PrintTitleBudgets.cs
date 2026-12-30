using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using PdfCore = OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Fact]
    public void SaveAsPdf_DenseMiddleTitleRowsRejectsExcessivePageProjection() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        sheet.Cell(1600, 1).Value("End");
        sheet.PageSetup.PrintArea = "A1:A1600";
        sheet.PageSetup.PrintTitles(firstRow: 3, lastRow: 1599, firstColumn: null, lastColumn: null);
        OfficeIMO.OfficeLimitExceededException error = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ToPdf(new ExcelPdfExportOptions {
            HeaderRowCount = 0, PageSize = new global::OfficeIMO.OfficePageSize(OfficeLength.Points(100), OfficeLength.Points(100)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeLength.Points(10))
        }).ToBytes());
        Assert.Contains("page projection", error.Message);
    }

    [Fact]
    public void SaveAsPdf_DenseMiddleTitleColumnsRejectsExcessivePageProjection() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        sheet.Cell(1, 1600).Value("End");
        sheet.PageSetup.PrintArea = "A1:BIN1";
        sheet.PageSetup.PrintTitles(firstRow: null, lastRow: null, firstColumn: 3, lastColumn: 1599);
        OfficeIMO.OfficeLimitExceededException error = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ToPdf(new ExcelPdfExportOptions {
            HeaderRowCount = 0, PageSize = new global::OfficeIMO.OfficePageSize(OfficeLength.Points(100), OfficeLength.Points(100)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeLength.Points(10))
        }).ToBytes());
        Assert.Contains("page projection", error.Message);
    }

    [Fact]
    public void SaveAsPdf_FlowTableBoundsCombinedManualBreakTitleProjection() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        sheet.Cell(50, 50).Value("End");
        sheet.PageSetup.PrintArea = "A1:AX50";
        sheet.PageSetup.PrintTitles(firstRow: 3, lastRow: 40, firstColumn: 3, lastColumn: 40);
        for (int index = 1; index < 50; index++) {
            sheet.AddManualRowPageBreak(index);
            sheet.AddManualColumnPageBreak(index);
        }
        OfficeIMO.OfficeLimitExceededException error = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ToPdf(new ExcelPdfExportOptions {
            HeaderRowCount = 0, WorksheetLayout = ExcelPdfWorksheetLayoutMode.FlowTable
        }).ToBytes());
        Assert.Contains("page projection", error.Message);
    }

    [Theory]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable)]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas)]
    public void SaveAsPdf_PrintAreasOfOneSheetShareTheRepeatedTitleAllowance(ExcelPdfWorksheetLayoutMode layout) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        sheet.Cell(250, 20).Value("End");
        sheet.Cell(250, 41).Value("End");
        // Each area repeats about 600,000 title cells: within the allowance alone, over it together.
        sheet.PageSetup.PrintArea = "A1:T250,V1:AO250";
        sheet.PageSetup.PrintTitles(firstRow: 3, lastRow: 249, firstColumn: null, lastColumn: null);
        for (int row = 1; row < 250; row++) sheet.AddManualRowPageBreak(row);
        ExcelPdfExportOptions Options() => new() { HeaderRowCount = 0, WorksheetLayout = layout };

        OfficeIMO.OfficeLimitExceededException error = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ToPdf(Options()).ToBytes());

        Assert.Contains("page projection", error.Message);
    }

    [Fact]
    public void SaveAsPdf_FitToHeightShrinksPastScalesWhoseTitlesRepeatTooOften() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        for (int row = 1; row <= 300; row++) sheet.Cell(row, 1).Value(row);
        sheet.PageSetup.PrintArea = "A1:A300";
        sheet.PageSetup.PrintTitles(firstRow: 2, lastRow: 200, firstColumn: null, lastColumn: null);
        sheet.PageSetup.FitToWidth = 1;
        sheet.PageSetup.FitToHeight = 2;

        // Half the rows on a page leave the titles no room, so they would repeat above every single row.
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new ExcelPdfExportOptions {
            HeaderRowCount = 0, WorksheetLayout = ExcelPdfWorksheetLayoutMode.WorksheetCanvas, MaxMaterializedWorksheetCells = 300
        }).ToBytes());

        Assert.Equal(2, pdf.NumberOfPages);
    }

    [Theory]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable)]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas)]
    public void SaveAsPdf_ConfiguredBudgetCountsRowsThatTheRowLimitLeavesOut(ExcelPdfWorksheetLayoutMode layout) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        foreach (int row in new[] { 1, 11, 30 }) sheet.Cell(row, 1).Value("Row");
        sheet.PageSetup.PrintArea = "A11:A30";
        sheet.PageSetup.PrintTitles(firstRow: 1, lastRow: 10, firstColumn: null, lastColumn: null);
        foreach (int row in new[] { 11, 12, 13 }) sheet.AddManualRowPageBreak(row);

        // 30 rows are read, 20 shown, and the titles repeated on four pages make 50.
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new ExcelPdfExportOptions {
            HeaderRowCount = 0, WorksheetLayout = layout, MaxRowsPerSheet = 20, MaxMaterializedWorksheetCells = 10
        }).ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.True(pdf.NumberOfPages > 0);
    }

    [Fact]
    public void SaveAsPdf_ProjectionUsesConfiguredWorksheetCellBudget() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        sheet.Cell(2, 2).Value("End");
        sheet.PageSetup.PrintArea = "A1:B2";
        sheet.PageSetup.PrintTitles(firstRow: 1, lastRow: 1, firstColumn: 1, lastColumn: 1);
        sheet.AddManualRowPageBreak(1);
        sheet.AddManualColumnPageBreak(1);
        OfficeIMO.OfficeLimitExceededException error = Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.ToPdf(new ExcelPdfExportOptions {
            HeaderRowCount = 0, WorksheetLayout = ExcelPdfWorksheetLayoutMode.FlowTable,
            MaxMaterializedWorksheetCells = 5
        }).ToBytes());
        Assert.Contains("page projection", error.Message);
    }

    [Fact]
    public void SaveAsPdf_MergedPrependedTitleRetainsFullGeometryWhenBodyRowsAreCapped() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        sheet.Cell(1, 1).Value("Merged");
        sheet.Cell(11, 1).Value("Body");
        sheet.Range("A1:A10").Merge();
        sheet.PageSetup.PrintArea = "A11:A11";
        sheet.PageSetup.PrintTitles(firstRow: 1, lastRow: 10, firstColumn: null, lastColumn: null);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new ExcelPdfExportOptions {
            HeaderRowCount = 0, MaxRowsPerSheet = 5,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeLength.Points(300), OfficeLength.Points(300)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeLength.Points(20))
        }).ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.True(pdf.NumberOfPages > 0);
    }
}
