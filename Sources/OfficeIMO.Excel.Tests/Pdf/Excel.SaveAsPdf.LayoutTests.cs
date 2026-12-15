using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using System.Globalization;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public partial class Excel {

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Uses_Worksheet_Column_Widths_And_Print_Scale() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfColumnWidths.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Widths" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("ARef");
            sheet.Cell(1, 2).Value("WideColumn");
            sheet.Cell(1, 3).Value("Tail");
            sheet.ColumnWidth(1, ExcelColumnWidth.Characters(8));
            sheet.ColumnWidth(2, ExcelColumnWidth.Characters(32));
            sheet.ColumnWidth(3, ExcelColumnWidth.Characters(8));
            sheet.PageSetup.Scale = 50;

            IReadOnlyList<ExcelColumnInfo> columns = sheet.GetColumnDefinitions();
            Assert.Equal(3, columns.Count);
            Assert.Equal(32, (columns[1].Width?.CharacterCount));
            Assert.True(columns[1].CustomWidth);
            Assert.Equal((uint)50, sheet.PageSetup.Scale);

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 0,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);
        string text = page.Text;
        Assert.Contains("ARef", text);
        Assert.Contains("WideColumn", text);
        Assert.Contains("Tail", text);

        double firstColumnX = page.Letters
            .Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .Min(letter => letter.StartBaseLine.X);
        double wideColumnX = FindFirstLetterStartX(page, "W");
        double tailX = FindFirstLetterStartX(page, "T");
        Assert.True(tailX - wideColumnX > (wideColumnX - firstColumnX) * 2D, $"Expected worksheet column width proportions to make the middle column visibly wider. A: {firstColumnX:0.##}, B: {wideColumnX:0.##}, C: {tailX:0.##}.");
        Assert.True(tailX < 190D, $"Expected worksheet print scale to narrow the rendered table. Tail x: {tailX:0.##}.");
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Uses_Worksheet_Row_Heights() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfRowHeights.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Heights" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("TopRow");
            sheet.Cell(2, 1).Value("TallRow");
            sheet.Cell(3, 1).Value("AfterTall");
            sheet.RowHeight(2, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(60)));

            ExcelRowInfo row = Assert.Single(sheet.GetRowDefinitions());
            Assert.Equal(2, row.Index);
            Assert.Equal(60, (row.Height?.PhysicalLength?.ToPoints()));
            Assert.True(row.CustomHeight);

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 0,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(260),OfficeIMO.OfficeLength.Points(260)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);
        string text = page.Text;
        Assert.Contains("TopRow", text);
        Assert.Contains("TallRow", text);
        Assert.Contains("AfterTall", text);

        double topY = FindWordStartY(page, "TopRow");
        double tallY = FindWordStartY(page, "TallRow");
        double afterY = FindWordStartY(page, "AfterTall");
        double defaultGap = topY - tallY;
        double customGap = tallY - afterY;
        Assert.True(defaultGap > customGap * 2D, $"Expected default bottom alignment to position the second row's text at the bottom of its taller row. First gap: {defaultGap:0.##}, following gap: {customGap:0.##}.");
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Canvas_Honors_Disabled_Worksheet_Dimensions() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfDisabledDimensions.xlsx");

        byte[] authoredBytes;
        byte[] uniformBytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Dimensions" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("A1");
            sheet.Cell(1, 2).Value("B1");
            sheet.Cell(1, 3).Value("C1");
            sheet.Cell(2, 1).Value("A2");
            sheet.Cell(3, 1).Value("A3");
            sheet.ColumnWidth(2, ExcelColumnWidth.Characters(32));
            sheet.RowHeight(2, ExcelColumnWidth.Length(OfficeIMO.OfficeLength.Points(60)));
            document.Save();

            var commonOptions = new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 0,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(600),OfficeIMO.OfficeLength.Points(500)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            };
            authoredBytes = document.ToPdf(commonOptions).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

            commonOptions.WorksheetFeatures &= ~(ExcelPdfWorksheetFeatures.ColumnWidths | ExcelPdfWorksheetFeatures.RowHeights);
            uniformBytes = document.ToPdf(commonOptions).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument authoredPdf = PdfPigDocument.Open(new MemoryStream(authoredBytes));
        var authoredPage = authoredPdf.GetPage(1);
        double authoredColumnOneX = FindWordStartX(authoredPage, "A1");
        double authoredColumnTwoX = FindWordStartX(authoredPage, "B1");
        double authoredColumnThreeX = FindWordStartX(authoredPage, "C1");
        double authoredRowOneY = FindWordStartY(authoredPage, "A1");
        double authoredRowTwoY = FindWordStartY(authoredPage, "A2");
        double authoredRowThreeY = FindWordStartY(authoredPage, "A3");
        Assert.True(authoredColumnThreeX - authoredColumnTwoX > (authoredColumnTwoX - authoredColumnOneX) * 2D);
        Assert.True(authoredRowOneY - authoredRowTwoY > (authoredRowTwoY - authoredRowThreeY) * 2D);

        using PdfPigDocument uniformPdf = PdfPigDocument.Open(new MemoryStream(uniformBytes));
        var uniformPage = uniformPdf.GetPage(1);
        double uniformColumnOneX = FindWordStartX(uniformPage, "A1");
        double uniformColumnTwoX = FindWordStartX(uniformPage, "B1");
        double uniformColumnThreeX = FindWordStartX(uniformPage, "C1");
        double uniformRowOneY = FindWordStartY(uniformPage, "A1");
        double uniformRowTwoY = FindWordStartY(uniformPage, "A2");
        double uniformRowThreeY = FindWordStartY(uniformPage, "A3");
        Assert.InRange(Math.Abs((uniformColumnTwoX - uniformColumnOneX) - (uniformColumnThreeX - uniformColumnTwoX)), 0D, 0.5D);
        Assert.InRange(Math.Abs((uniformRowOneY - uniformRowTwoY) - (uniformRowTwoY - uniformRowThreeY)), 0D, 0.5D);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Omits_Hidden_Rows_And_Columns() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfHiddenRowsColumns.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "VisibleOnly" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("VisibleHeader");
            sheet.Cell(1, 2).Value("HiddenColumnValue");
            sheet.Cell(2, 1).Value("HiddenRowValue");
            sheet.Cell(3, 1).Value("VisibleTail");
            sheet.ColumnHidden(2, true);
            sheet.RowHidden(2, true);

            ExcelColumnInfo column = Assert.Single(sheet.GetColumnDefinitions());
            Assert.Equal(2, column.StartIndex);
            Assert.Equal(2, column.EndIndex);
            Assert.True(column.Hidden);

            ExcelRowInfo row = Assert.Single(sheet.GetRowDefinitions());
            Assert.Equal(2, row.Index);
            Assert.True(row.Hidden);

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 0,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("VisibleHeader", text);
        Assert.Contains("VisibleTail", text);
        Assert.DoesNotContain("HiddenColumnValue", text);
        Assert.DoesNotContain("HiddenRowValue", text);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Maps_Merged_Cells_To_Table_Spans() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfMergedCells.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Merged" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("MergedTitle");
            sheet.Cell(1, 3).Value("TailCell");
            sheet.Cell(2, 1).Value("ColumnA");
            sheet.Cell(2, 2).Value("ColumnB");
            sheet.Cell(2, 3).Value("ColumnC");
            sheet.Range("A1:B1").Merge();

            ExcelMergedRangeInfo mergedRange = Assert.Single(sheet.GetMergedRanges());
            Assert.Equal("A1:B1", mergedRange.A1Range);
            Assert.Equal(1, mergedRange.StartRow);
            Assert.Equal(1, mergedRange.StartColumn);
            Assert.Equal(1, mergedRange.EndRow);
            Assert.Equal(2, mergedRange.EndColumn);

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 0,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);
        string text = page.Text;
        Assert.Contains("MergedTitle", text);
        Assert.Contains("TailCell", text);
        Assert.Contains("ColumnA", text);
        Assert.Contains("ColumnB", text);
        Assert.Contains("ColumnC", text);

        double mergedTitleX = FindWordStartX(page, "MergedTitle");
        double tailCellX = FindWordStartX(page, "TailCell");
        double columnBX = FindWordStartX(page, "ColumnB");
        double columnCX = FindWordStartX(page, "ColumnC");

        Assert.True(tailCellX > columnBX + 30D, $"Expected tail cell after A1:B1 merge to render in the third visual column. Tail x: {tailCellX:0.##}, ColumnB x: {columnBX:0.##}.");
        Assert.InRange(tailCellX, columnCX - 4D, columnCX + 4D);
        Assert.True(mergedTitleX < columnBX, $"Expected merged title to start in the first visual column. Title x: {mergedTitleX:0.##}, ColumnB x: {columnBX:0.##}.");
    }

}
