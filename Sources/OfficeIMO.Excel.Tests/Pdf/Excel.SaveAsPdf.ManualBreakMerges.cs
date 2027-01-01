using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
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
    public void SaveAsPdf_ImportedFractionalRowHeightsRetainMergedTextAcrossManualBreak(ExcelPdfWorksheetLayoutMode layout) {
        using var workbook = new MemoryStream();
        using (SpreadsheetDocument package = SpreadsheetDocument.Create(workbook, SpreadsheetDocumentType.Workbook, true)) {
            WorkbookPart workbookPart = package.AddWorkbookPart();
            WorksheetPart worksheetPart = workbookPart.AddNewPart<WorksheetPart>("sheet");
            workbookPart.Workbook = new Workbook(
                new Sheets(new Sheet { Id = "sheet", SheetId = 1U, Name = "Report" }),
                new DefinedNames(new DefinedName {
                    Name = "_xlnm.Print_Area", LocalSheetId = 0U, Text = "'Report'!$A$1:$D$4"
                }));
            // Import unquantized OOXML heights: each fragment rounds up in EMUs,
            // while the full two-row height rounds down. SetRowHeight would hide it.
            const string worksheetXml = """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <dimension ref="A1:D4"/>
                  <sheetFormatPr defaultRowHeight="36"/>
                  <cols><col min="1" max="4" width="15" customWidth="1"/></cols>
                  <sheetData>
                    <row r="1"><c r="A1" t="inlineStr"><is><t>FirstPage</t></is></c></row>
                    <row r="2" ht="15.1236" customHeight="1"><c r="A2" t="inlineStr"><is><t>Merged</t></is></c></row>
                    <row r="3" ht="15.1236" customHeight="1"/>
                    <row r="4"><c r="D4" t="inlineStr"><is><t>LastPage</t></is></c></row>
                  </sheetData>
                  <mergeCells count="1"><mergeCell ref="A2:A3"/></mergeCells>
                  <rowBreaks count="1" manualBreakCount="1"><brk id="2" min="0" max="16383" man="1"/></rowBreaks>
                </worksheet>
                """;
            using var worksheetXmlStream = new MemoryStream(Encoding.UTF8.GetBytes(worksheetXml));
            worksheetPart.FeedData(worksheetXmlStream);
        }

        workbook.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(workbook);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false, HeaderRowCount = 0, WorksheetLayout = layout,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(700), OfficeIMO.OfficeLength.Points(500)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(20))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.False(string.IsNullOrWhiteSpace(pdf.GetPage(1).Text));
        Assert.False(string.IsNullOrWhiteSpace(pdf.GetPage(2).Text));
        Assert.Contains("FirstPage", pdf.GetPage(1).Text);
        Assert.Contains("LastPage", pdf.GetPage(2).Text);
        Assert.Contains("Merged", pdf.GetPage(2).Text);
        Assert.DoesNotContain("Merged", pdf.GetPage(1).Text);
    }

    [Theory]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas, false)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable, false)]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas, true)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable, true)]
    public void SaveAsPdf_ConditionalMergeDecorationsRetainTheirFullGeometryAcrossBreaks(ExcelPdfWorksheetLayoutMode layout, bool bar) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        for (int row = 1; row <= 4; row++) sheet.RowHeight(row, OfficeIMO.OfficeLength.Points(36));
        for (int column = 1; column <= 4; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(15));
        sheet.Cell(1, 1).Value(0); sheet.Cell(2, 2).Value(50); sheet.Cell(4, 4).Value(100);
        sheet.Range("B2:C3").Merge();
        if (bar) sheet.Range("A1:D4").ConditionalFormat().DataBar(global::OfficeIMO.OfficeColor.FromRgba(0x5B, 0x9B, 0xD5, 0xFF));
        else sheet.Range("A1:D4").ConditionalFormat().ColorScale(global::OfficeIMO.OfficeColor.FromRgba(0xFF, 0x00, 0x00, 0xFF), global::OfficeIMO.OfficeColor.FromRgba(0x00, 0xFF, 0x00, 0xFF));
        sheet.PageSetup.PrintArea = "A1:D4";
        sheet.AddManualRowPageBreak(2); sheet.AddManualColumnPageBreak(2);
        byte[] bytes = document.ToPdf(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false, HeaderRowCount = 0, WorksheetLayout = layout,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(700),OfficeIMO.OfficeLength.Points(500)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(20))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Equal(4, pdf.NumberOfPages);
        Assert.Contains("50", pdf.GetPage(4).Text);
        string content = PdfOperatorSearchText.From(bytes);
        string color = bar ? " sh\n" : "0.502 0.502 0 rg";
        Assert.Equal(4, content.Split(new[] { color }, StringSplitOptions.None).Length - 1);
        // Every bar fades from the blue of the rule.
        if (bar) Assert.All(content.Split('\n').Where(line => line.Contains("/C0 ")), line => Assert.Contains("/C0 [0.357 0.608 0.835]", line));
        Assert.Equal(bar, content.Contains("/C0 "));
    }

    [Theory]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable)]
    public void SaveAsPdf_MergedDiagonalBordersRemainOnTheFragmentContainingTheSourceAnchor(ExcelPdfWorksheetLayoutMode layout) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        for (int row = 1; row <= 4; row++) sheet.RowHeight(row, OfficeIMO.OfficeLength.Points(36));
        for (int column = 1; column <= 4; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(15));
        sheet.Cell(1, 1).Value("Start"); sheet.Cell(2, 2).Value("End");
        sheet.Range("B2:C3").Merge();
        sheet.Cell(2, 2).DiagonalBorder(ExcelBorderStyle.Thin, global::OfficeIMO.OfficeColor.Parse("B91C1C"), diagonalUp: true, diagonalDown: true);
        sheet.PageSetup.PrintArea = "A1:D4";
        sheet.AddManualRowPageBreak(2); sheet.AddManualColumnPageBreak(2);
        byte[] bytes = document.ToPdf(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false, HeaderRowCount = 0, WorksheetLayout = layout,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(700),OfficeIMO.OfficeLength.Points(500)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(20))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Equal(4, pdf.NumberOfPages);
        string content = PdfOperatorSearchText.From(bytes);
        // Both diagonals are drawn once, in one or two scopes of their colour.
        int strokes = content.Split(new[] { "0.725 0.11 0.11 RG" }, StringSplitOptions.None).Skip(1)
            .Sum(scope => scope.Split('\n').TakeWhile(line => line != "Q").Count(line => line.EndsWith(" S", StringComparison.Ordinal)));
        Assert.Equal(2, strokes);
    }
    [Theory]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable)]
    public void SaveAsPdf_MergedCenteredWrappedTextPreservesFullyVisibleLinesOnBothSidesOfTheBreak(ExcelPdfWorksheetLayoutMode layout) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        for (int row = 1; row <= 4; row++) sheet.RowHeight(row, OfficeIMO.OfficeLength.Points(50));
        for (int column = 1; column <= 4; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(15));
        sheet.Cell(1, 1).Value("Start"); sheet.Cell(4, 4).Value("End");
        sheet.Range("A2:B3").Merge();
        sheet.Cell(2, 1).Value("WrapOne\nWrapTwo\nWrapThree\nWrapFour");
        sheet.Cell(2, 1).HorizontalAlignment(ExcelHorizontalAlignment.Center);
        sheet.Cell(2, 1).VerticalAlignment(ExcelVerticalAlignment.Center);
        sheet.Cell(2, 1).FontFamily("Arial"); sheet.Cell(2, 1).FontSize(global::OfficeIMO.OfficeLength.Points(11)); sheet.Cell(2, 1).WrapText();
        sheet.PageSetup.PrintArea = "A1:D4"; sheet.AddManualRowPageBreak(2);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false, HeaderRowCount = 0, WorksheetLayout = layout,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(700),OfficeIMO.OfficeLength.Points(500)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(20))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("WrapOne", pdf.GetPage(1).Text); Assert.Contains("WrapTwo", pdf.GetPage(1).Text);
        // A glyph intersecting the page cut is clipped visually. PDF text readers
        // can still report that partial line, so assert only wholly excluded lines.
        Assert.DoesNotContain("WrapFour", pdf.GetPage(1).Text);
        Assert.Contains("WrapThree", pdf.GetPage(2).Text); Assert.Contains("WrapFour", pdf.GetPage(2).Text);
        Assert.DoesNotContain("WrapOne", pdf.GetPage(2).Text);
    }
    [Theory]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable)]
    public void SaveAsPdf_MergeCrossingBothBreakAxesKeepsRightBottomTextOnTheLastPage(ExcelPdfWorksheetLayoutMode layout) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        for (int row = 1; row <= 4; row++) sheet.RowHeight(row, OfficeIMO.OfficeLength.Points(36));
        for (int column = 1; column <= 4; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(15));
        sheet.Cell(1, 1).Value("Start");
        sheet.Cell(2, 2).Value("End");
        sheet.Cell(2, 2).HorizontalAlignment(ExcelHorizontalAlignment.Right);
        sheet.Cell(2, 2).VerticalAlignment(ExcelVerticalAlignment.Bottom);
        sheet.Range("B2:C3").Merge();
        sheet.PageSetup.PrintArea = "A1:D4";
        sheet.AddManualRowPageBreak(2);
        sheet.AddManualColumnPageBreak(2);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false, HeaderRowCount = 0, WorksheetLayout = layout,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(700),OfficeIMO.OfficeLength.Points(500)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(20))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(4, pdf.NumberOfPages);
        Assert.Contains("Start", pdf.GetPage(1).Text);
        Assert.Contains("End", pdf.GetPage(4).Text);
        for (int page = 1; page <= 3; page++) Assert.DoesNotContain("End", pdf.GetPage(page).Text);
    }

    [Theory]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas, true, true)]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas, false, true)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable, true, true)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable, false, true)]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas, true, false)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable, true, false)]
    public void SaveAsPdf_ManualBreakAcrossMergeRetainsTheFullCellTextGeometry(ExcelPdfWorksheetLayoutMode layout, bool rowBreak, bool explicitAlignment) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        for (int row = 1; row <= 4; row++) sheet.RowHeight(row, OfficeIMO.OfficeLength.Points(36));
        for (int column = 1; column <= 4; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(15));
        sheet.Cell(1, 1).Value("FirstPage");
        sheet.Cell(4, 4).Value("LastPage");
        sheet.Cell(rowBreak ? 2 : 1, rowBreak ? 1 : 2).Value("Merged");
        if (explicitAlignment) sheet.Cell(rowBreak ? 2 : 1, rowBreak ? 1 : 2).VerticalAlignment(ExcelVerticalAlignment.Bottom);
        sheet.Range(rowBreak ? "A2:A3" : "B1:C1").Merge();
        sheet.PageSetup.PrintArea = "A1:D4";
        if (rowBreak) sheet.AddManualRowPageBreak(2);
        else sheet.AddManualColumnPageBreak(2);
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false, HeaderRowCount = 0, WorksheetLayout = layout,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(700),OfficeIMO.OfficeLength.Points(500)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(20))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("FirstPage", pdf.GetPage(1).Text);
        Assert.Contains("LastPage", pdf.GetPage(2).Text);
        Assert.Contains("Merged", pdf.GetPage(rowBreak ? 2 : 1).Text);
        Assert.DoesNotContain("Merged", pdf.GetPage(rowBreak ? 1 : 2).Text);
    }

    [Theory]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas, true)]
    [InlineData(ExcelPdfWorksheetLayoutMode.WorksheetCanvas, false)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable, true)]
    [InlineData(ExcelPdfWorksheetLayoutMode.FlowTable, false)]
    public void SaveAsPdf_ManualBreakIsRetainedWhenNextMergeDoesNotCrossItsAxis(ExcelPdfWorksheetLayoutMode layout, bool rowBreak) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        sheet.Cell(1, 1).Value("BeforeBreak");
        sheet.Cell(rowBreak ? 3 : 1, rowBreak ? 1 : 3).Value("AfterBreak");
        sheet.Range(rowBreak ? "A3:B3" : "C1:C2").Merge();
        sheet.PageSetup.PrintArea = "A1:D4";
        if (rowBreak) {
            sheet.PageSetup.PrintTitles(firstRow: 3, lastRow: 3, firstColumn: null, lastColumn: null);
            sheet.AddManualRowPageBreak(2);
        } else {
            sheet.PageSetup.PrintTitles(firstRow: null, lastRow: null, firstColumn: 3, lastColumn: 3);
            sheet.AddManualColumnPageBreak(2);
        }
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false, HeaderRowCount = 0, WorksheetLayout = layout,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(700),OfficeIMO.OfficeLength.Points(500)), Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(20))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("BeforeBreak", pdf.GetPage(1).Text);
        Assert.DoesNotContain("AfterBreak", pdf.GetPage(1).Text);
        Assert.Contains("AfterBreak", pdf.GetPage(2).Text);
        Assert.DoesNotContain("BeforeBreak", pdf.GetPage(2).Text);
    }
}
