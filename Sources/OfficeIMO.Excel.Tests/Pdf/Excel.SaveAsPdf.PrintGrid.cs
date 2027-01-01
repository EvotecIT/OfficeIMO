using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using PdfPigPage = UglyToad.PdfPig.Content.Page;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    // The sizes are those of pages that Excel printed in Calibri 11.
    [Theory]
    [InlineData(true, false, 0.48, 0.48)]
    [InlineData(false, true, 21.26, 15.00)]
    [InlineData(true, true, 21.26, 15.00)]
    public void PrintedGridlinesAndHeadingsTakeTheRoomOfExcel(bool gridLines, bool headings, double right, double down) {
        PdfPigPage plain = Page(Grid(false, false)), page = Page(Grid(gridLines, headings));

        Assert.InRange(FindWordStartX(page, "First") - FindWordStartX(plain, "First"), right - 0.1D, right + 0.1D);
        Assert.InRange(FindWordStartY(plain, "First") - FindWordStartY(page, "First"), down - 0.1D, down + 0.1D);
        string[] names = page.GetWords().Select(word => word.Text).Where(text => text is "A" or "B" or "C" or "1" or "2" or "3").OrderBy(text => text, StringComparer.Ordinal).ToArray();
        Assert.Equal(headings ? new[] { "1", "2", "3", "A", "B", "C" } : Array.Empty<string>(), names);
        // Two lines between three columns and two between three rows.
        Assert.Equal(gridLines ? 4 : 0, GridLines(page).Count);
    }

    [Fact]
    public void GridlinesStopAtFillsMergesAndRunningText() {
        byte[] bytes = Grid(true, false, sheet => {
            sheet.Cell(1, 1).Value("Text that runs on over cells");
            sheet.CellBackground(2, 1, "#FFFFFF");
            sheet.Range("B3:C3").Merge();
        });

        var lines = GridLines(Page(bytes));
        // Between A and B only the third row has a line. Between B and C the text and the merge leave that of the second row.
        Assert.Equal(new[] { 1, 1 }, lines.Where(line => line.Width < 1D).OrderBy(line => line.X).Select(line => (int)Math.Round(line.Height / 14.52D)).ToArray());
        // The fill in A2 hides the lines above and below it.
        var horizontal = lines.Where(line => line.Width >= 1D).ToList();
        Assert.Equal(2, horizontal.Count);
        Assert.All(horizontal, line => Assert.Equal(103.2D, line.Width, 0));
    }

    [Fact]
    public void HeadingsStartAtTheFirstCellAndReachOverDrawings() {
        byte[] bytes = Grid(false, true, sheet => {
            sheet.Cell(1, 1).Clear();
            sheet.Cell(3, 3).Clear();
            sheet.Cell(2, 2).Value("Body");
            sheet.AddShape("D4:E5");
        });

        string[] words = Page(bytes).GetWords().Select(word => word.Text).ToArray();
        Assert.All(new[] { "A", "E", "1", "5" }, heading => Assert.Contains(heading, words));
        Assert.DoesNotContain("F", words);
        Assert.DoesNotContain("6", words);
    }

    [Fact]
    public void RowHeadingsHaveRoomForTheLastRowOfADrawing() {
        PdfPigPage Last(string cells) {
            PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(Grid(false, true, sheet => sheet.AddShape(cells))));
            return pdf.GetPage(pdf.NumberOfPages);
        }

        Assert.InRange(FindWordStartX(Last("A990:B1010"), "A") - FindWordStartX(Last("A980:B990"), "A"), 5D, 6D);
    }

    [Fact]
    public void BlankCellsBeforeTheValuesNeverExceedTheLimit() {
        using ExcelDocument document = ExcelDocument.Create();
        for (int index = 1; index <= 12; index++) {
            ExcelSheet sheet = document.AddSheet("Sheet" + index);
            sheet.Cell(6, 6).Value("Value" + index);
            sheet.PageSetup.PrintHeadings = true;
        }

        byte[] bytes = document.ToPdf(new ExcelPdfExportOptions { IncludeSheetHeadings = false, MaxMaterializedWorksheetCells = 40 }).ToBytes();

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string[][] pages = pdf.GetPages().Select(page => page.GetWords().Select(word => word.Text).ToArray()).ToArray();
        Assert.Equal(12, pages.Length);
        Assert.Contains("A", pages[0]);
        Assert.All(pages.Skip(1), words => Assert.DoesNotContain("A", words));
        Assert.All(pages, words => Assert.Contains("F", words));
    }

    [Fact]
    public void BlankCellsNeverMakeARangeTooLargeToRead() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(2, 1).Value("First");
        sheet.Cell(41, 8).Value("Last");
        sheet.PageSetup.PrintHeadings = true;

        // A2:H41 has 320 cells, eight times the limit, which is the most that a range can span.
        byte[] bytes = document.ToPdf(new ExcelPdfExportOptions { IncludeSheetHeadings = false, MaxMaterializedWorksheetCells = 40 }).ToBytes();

        string[] words = Page(bytes).GetWords().Select(word => word.Text).ToArray();
        Assert.Contains("2", words);
        Assert.DoesNotContain("1", words);
    }

    [Fact]
    public void HeaderRowsBelowBlankRowsRepeatWithHeadings() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(5, 1).Value("Header");
        for (int row = 6; row <= 70; row++) sheet.Cell(row, 1).Value("Body");
        sheet.PageSetup.PrintHeadings = true;

        byte[] bytes = document.ToPdf(new ExcelPdfExportOptions { IncludeSheetHeadings = false, HeaderRowCount = 1 }).ToBytes();

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.All(pdf.GetPages(), page => Assert.Single(page.GetWords(), word => word.Text == "Header"));
    }

    [Fact]
    public void HeadingsOfARightToLeftSheetStandAtItsRight() {
        PdfPigPage page = Page(Grid(true, true, sheet => sheet.View.RightToLeft = true));

        Assert.True(FindWordStartX(page, "1") > FindWordStartX(page, "A"));
        Assert.True(FindWordStartX(page, "A") > FindWordStartX(page, "B"));
    }

    [Fact]
    public void ASheetWithHeadingsFitsItsPages() {
        byte[] bytes = Grid(true, true, sheet => {
            sheet.Cell(60, 12).Value("Last");
            sheet.PageSetup.FitToWidth = 1;
            sheet.PageSetup.FitToHeight = 1;
        });

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        PdfPigPage page = Assert.Single(pdf.GetPages());
        Assert.All(new[] { "L", "60", "Last" }, text => Assert.Contains(text, page.GetWords().Select(word => word.Text)));
    }

    [Fact]
    public void TextCentredAcrossCellsIsNotCutAtItsOwn() {
        byte[] bytes = Grid(false, false, sheet => {
            for (int column = 1; column <= 3; column++) sheet.Cell(2, column).HorizontalAlignment(ExcelHorizontalAlignment.CenterContinuous);
            sheet.Cell(2, 1).Value("Centred");
        });

        PdfPigPage page = Page(bytes);
        var word = Assert.Single(page.GetWords(), item => item.Text == "Centred");
        Assert.Equal(0.7D * 72D + 1.5D * 51.57D, (word.Letters[0].StartBaseLine.X + word.Letters[word.Letters.Count - 1].EndBaseLine.X) / 2D, 0);
    }

    private static byte[] Grid(bool gridLines, bool headings, Action<ExcelSheet>? change = null) {
        using ExcelDocument created = ExcelDocument.Create(new ExcelCreateOptions { FirstSheetName = "Grid" });
        ExcelSheet sheet = created.Sheets[0];
        sheet.Cell(1, 1).Value("First");
        sheet.Cell(3, 3).Value("End");
        sheet.PageSetup.PrintGridLines = gridLines;
        sheet.PageSetup.PrintHeadings = headings;
        change?.Invoke(sheet);
        var stream = new MemoryStream();
        created.Save(stream);
        using (SpreadsheetDocument package = SpreadsheetDocument.Open(stream, true)) {
            Font font = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Fonts!.Elements<Font>().First();
            font.RemoveAllChildren();
            font.Append(new FontSize { Val = 11D }, new FontName { Val = "Calibri" });
        }
        stream.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(stream);
        return document.ToPdf(new ExcelPdfExportOptions { IncludeSheetHeadings = false }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
    }

    private static PdfPigPage Page(byte[] bytes) => PdfPigDocument.Open(new MemoryStream(bytes)).GetPage(1);

    private static List<(double X, double Width, double Height)> GridLines(PdfPigPage page) => page.Paths
        .Where(path => path.IsStroked && Math.Abs(path.LineWidth - 0.14D) < 0.01D).Select(path => path.GetBoundingRectangle()!.Value)
        .Select(box => ((double)box.Left, (double)box.Width, (double)box.Height)).ToList();
}
