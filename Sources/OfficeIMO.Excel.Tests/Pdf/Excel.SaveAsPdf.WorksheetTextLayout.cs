using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Drawing;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    private static PdfPigDocument OpenWorksheetPdf(ExcelDocument document, ExcelPdfExportOptions? options = null) =>
        PdfPigDocument.Open(document.ToPdf(options ?? new ExcelPdfExportOptions()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));

    /// <summary>Registers a bundled font as the workbook default so column units and "####" decisions are deterministic.</summary>
    private static ExcelPdfExportOptions CreateDeterministicFontOptions() => new ExcelPdfExportOptions {
        PdfOptions = new OfficeIMO.Pdf.PdfCreateOptions().RegisterNamedFontFamily(new OfficeIMO.Pdf.PdfEmbeddedFontFamily(
            OfficeTheme.Default.Fonts.Body.Family, OfficeIMO.TestAssets.PdfTestFontAssets.LoadBundledOpenTypeCffFont()))
    };

    private static string GetPageText(UglyToad.PdfPig.Content.Page page) =>
        string.Join(" ", page.GetWords().Select(word => word.Text));

    private static List<OfficeDiagnostic> ConvertAndCollectClippedCells(ExcelDocument document) {
        using var stream = new MemoryStream();
        OfficeConversionReport report = document.SaveAsPdf(stream);
        return report.Diagnostics.Where(diagnostic => diagnostic.Code == "table-cell-content-clipped").ToList();
    }

    [Fact]
    public void SaveAsPdf_LeftAlignedTextOverflowsIntoEmptyNeighbours() {
        using ExcelDocument spilled = ExcelDocument.Create();
        ExcelSheet sheet = spilled.AddSheet("Overflow");
        sheet.Cell(1, 1).Value("Quarterly sales against target and plan");
        sheet.Cell(1, 5).Value("Edge");
        Assert.Empty(ConvertAndCollectClippedCells(spilled));

        using ExcelDocument blocked = ExcelDocument.Create();
        ExcelSheet blockedSheet = blocked.AddSheet("Blocked");
        blockedSheet.Cell(1, 1).Value("Quarterly sales against target and plan");
        blockedSheet.Cell(1, 2).Value("Next");
        // A neighbour with a value stops the overflow, as in Excel.
        Assert.Single(ConvertAndCollectClippedCells(blocked));
    }

    [Fact]
    public void SaveAsPdf_CellLinesShareTheBaselineOfTheirRowAndDistributedLinesFillTheCell() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Lines");
        sheet.Cell(1, 1).Value("Small");
        sheet.Cell(1, 2).Value("Large");
        sheet.Cell(1, 2).FontSize = OfficeLength.Points(24D);
        sheet.Cell(1, 3).Value("Indented");
        sheet.Cell(1, 3).HorizontalAlignment(ExcelHorizontalAlignment.Left);
        sheet.Cell(1, 3).Indent = 2;
        sheet.Cell(2, 1).Value("Top\nMiddle\nLast");
        sheet.Cell(2, 1).VerticalAlignment(ExcelVerticalAlignment.Distributed);
        sheet.Cell(2, 3).Value("Plain");
        sheet.Cell(3, 1).Value("Note");
        sheet.Cell(3, 2).RichText(new ExcelRichTextRun("Tiny "), new ExcelRichTextRun("Huge") { FontSize = OfficeLength.Points(24D) });
        sheet.SetExactRowHeight(1, OfficeLength.Points(40D));
        sheet.SetExactRowHeight(2, OfficeLength.Points(120D));
        sheet.SetExactRowHeight(3, OfficeLength.Points(40D));
        sheet.Cell(4, 1).Value("Deep");
        sheet.Cell(4, 1).FontSize = OfficeLength.Points(24D);
        sheet.SetExactRowHeight(4, OfficeLength.Points(40D));

        using PdfPigDocument pdf = OpenWorksheetPdf(document);
        var words = pdf.GetPage(1).GetWords().ToDictionary(word => word.Text, word => word.Letters[0].StartBaseLine);
        Assert.Equal(words["Small"].Y, words["Large"].Y, 1);
        // The largest part of mixed text sets the baseline of its row as a cell of that size does.
        Assert.Equal((words["Small"].Y - words["Note"].Y) / 4D, words["Note"].Y - words["Deep"].Y, 1);
        Assert.InRange(words["Indented"].X - words["Plain"].X, 15D, 25D);
        Assert.InRange(words["Last"].Y - words["Plain"].Y, -0.5D, 0.5D);
        Assert.Equal(words["Top"].Y - words["Middle"].Y, words["Middle"].Y - words["Last"].Y, 1);
        Assert.InRange(words["Top"].Y - words["Last"].Y, 95D, 115D);
    }

    // Excel applies an indent to left, right and distributed text only, also where the format of another cell still holds one.
    [Theory]
    [InlineData(ExcelPdfWorksheetRead.Full)]
    [InlineData(ExcelPdfWorksheetRead.Bounded)]
    public void SaveAsPdf_IndentsNarrowOnlyTheTextThatMoves(ExcelPdfWorksheetRead read) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Indents");
        for (int row = 1; row <= 3; row++) {
            sheet.Cell(row, 1).Value(row == 1 ? 1234.5 : "one two");
            sheet.Cell(row, 1).HorizontalAlignment(row == 3 ? ExcelHorizontalAlignment.Left : ExcelHorizontalAlignment.Center);
            sheet.Cell(row, 1).Indent = 2;
            if (row > 1) sheet.Cell(row, 1).WrapText();
            sheet.Cell(row, 2).Value("row" + row);
        }
        sheet.Cell(1, 1).NumberFormat("0.00");
        sheet.Cell(4, 2).Value("row4");
        ExcelPdfExportOptions options = CreateDeterministicFontOptions();
        options.WorksheetRead = read;
        if (read == ExcelPdfWorksheetRead.Bounded) options.MaxRowsPerSheet = 10;

        using var stream = new MemoryStream();
        document.Save(stream);
        stream.Position = 0;
        using ExcelDocument loaded = ExcelDocument.Load(stream);
        using PdfPigDocument pdf = OpenWorksheetPdf(loaded, options);
        var words = pdf.GetPage(1).GetWords().GroupBy(word => word.Text).ToDictionary(group => group.Key, group => group.Select(word => word.Letters[0].StartBaseLine.Y).ToArray());
        Assert.Contains("1234.50", words.Keys);
        double line = words["row1"][0] - words["row2"][0];
        Assert.Equal(words["one"][0], words["two"][0], 1);
        // The left text has less room, so its row holds two lines.
        Assert.True(words["one"][1] > words["two"][1] + 5D);
        Assert.InRange(words["row2"][0] - words["row3"][0], line * 1.7D, line * 2.3D);
    }

    [Fact]
    public void SaveAsPdf_TextShrunkToFitKeepsItsRowInPlace() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Shrink");
        for (int row = 1; row <= 2; row++) {
            sheet.Cell(row, 1).Value(row == 1 ? "A long text that shrinks a lot" : "Plain");
            sheet.Cell(row, 2).Value("near" + row);
            sheet.SetExactRowHeight(row, OfficeLength.Points(15D));
        }
        sheet.Cell(1, 1).FontSize(OfficeLength.Points(100D));
        sheet.Cell(1, 1).ShrinkToFit();

        using PdfPigDocument pdf = OpenWorksheetPdf(document);
        var letters = pdf.GetPage(1).GetWords().GroupBy(word => word.Text).ToDictionary(group => group.Key, group => group.First().Letters[0].StartBaseLine.Y);
        Assert.Equal(letters["near1"], letters["shrinks"], 1);
        Assert.Equal(15D, letters["near1"] - letters["near2"], 0);
    }

    [Fact]
    public void SaveAsPdf_TextShrunkToFitKeepsItsRowInPlaceAtAnyPageScale() {
        double full = RowStep(100), half = RowStep(50);
        Assert.Equal(full / 2D, half, 1);

        static double RowStep(uint scale) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Shrink");
            sheet.PageSetup.Scale = scale;
            for (int row = 1; row <= 2; row++) {
                sheet.Cell(row, 2).Value("near" + row);
                sheet.SetExactRowHeight(row, OfficeLength.Points(100D));
            }
            sheet.Cell(1, 1).Value("mmm");
            sheet.Cell(1, 1).FontSize(OfficeLength.Points(36D));
            sheet.Cell(1, 1).ShrinkToFit();
            using PdfPigDocument pdf = OpenWorksheetPdf(document);
            var words = pdf.GetPage(1).GetWords().ToDictionary(word => word.Text, word => word.Letters[0].StartBaseLine.Y);
            return words["near1"] - words["near2"];
        }
    }

    [Theory]
    [InlineData("B1:B2", false)]
    [InlineData("B1:C1", true)]
    public void SaveAsPdf_APageBreakThroughAMergeKeepsTheTextBesideItInPlace(string merge, bool shrink) {
        Assert.Equal(Baseline(false), Baseline(true), 1);

        double Baseline(bool split) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Merge");
            sheet.Cell(1, 1).Value("near");
            sheet.Cell(1, 2).Value("mm");
            sheet.Cell(1, 2).FontSize(OfficeLength.Points(36D));
            if (shrink) sheet.Cell(1, 2).ShrinkToFit();
            sheet.Range(merge).Merge();
            for (int row = 1; row <= 2; row++) sheet.SetExactRowHeight(row, OfficeLength.Points(100D));
            if (split && shrink) sheet.AddManualColumnPageBreak(2);
            else if (split) sheet.AddManualRowPageBreak(1);
            using PdfPigDocument pdf = OpenWorksheetPdf(document);
            Assert.Equal(split ? 2 : 1, pdf.NumberOfPages);
            return pdf.GetPage(1).GetWords().First(word => word.Text == "near").Letters[0].StartBaseLine.Y;
        }
    }

    [Fact]
    public void SaveAsPdf_DistributedTextOnItsSideKeepsItsVerticalAlignment() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Turned");
        for (int column = 1; column <= 2; column++) {
            sheet.Cell(1, column).Value(column == 1 ? "Left" : "Spread");
            sheet.Cell(1, column).HorizontalAlignment(column == 1 ? ExcelHorizontalAlignment.Left : ExcelHorizontalAlignment.Distributed);
            sheet.Cell(1, column).TextRotation(90);
        }
        sheet.SetExactRowHeight(1, OfficeLength.Points(200D));

        using PdfPigDocument pdf = OpenWorksheetPdf(document);
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal(letters.First(letter => letter.Value == "L").StartBaseLine.Y, letters.First(letter => letter.Value == "S").StartBaseLine.Y, 1);
    }

    [Fact]
    public void SaveAsPdf_LinesSpreadOverAMergeThatContinuesOnTheNextPage() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Merge");
        sheet.Cell(1, 1).Value("Top\nMiddle\nLast");
        sheet.Cell(1, 1).VerticalAlignment(ExcelVerticalAlignment.Distributed);
        sheet.Range("A1:A4").Merge();
        for (int row = 1; row <= 4; row++) sheet.SetExactRowHeight(row, OfficeLength.Points(100D));
        sheet.AddManualRowPageBreak(2);

        using PdfPigDocument pdf = OpenWorksheetPdf(document);
        Assert.Contains("Top", GetPageText(pdf.GetPage(1)));
        Assert.Contains("Last", GetPageText(pdf.GetPage(2)));
        Assert.True(pdf.GetPage(1).GetWords().First(word => word.Text == "Top").BoundingBox.Top > pdf.GetPage(1).Height - 54D - 30D);
    }

    [Fact]
    public void SaveAsPdf_RightAndCentreAlignedTextOverflowTowardsEmptyNeighbours() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Overflow");
        sheet.Cell(1, 1).Value("A1");
        sheet.Cell(1, 4).Value("Right aligned label spills left");
        sheet.Cell(1, 4).HorizontalAlignment(ExcelHorizontalAlignment.Right);
        sheet.Cell(2, 3).Value("Centred label spills");
        sheet.Cell(2, 3).HorizontalAlignment(ExcelHorizontalAlignment.Center);
        sheet.Cell(2, 6).Value("F2");
        Assert.Empty(ConvertAndCollectClippedCells(document));

        using PdfPigDocument pdf = OpenWorksheetPdf(document);
        var page = pdf.GetPage(1);
        double a1Start = FindWordStartX(page, "A1");
        double fiveColumns = FindWordStartX(page, "F2") - a1Start;
        // Right-aligned text in column D starts left of column D.
        Assert.True(FindWordStartX(page, "Right") < a1Start + 3D * fiveColumns / 5D);
        // Centred text in column C starts left of column C.
        Assert.True(FindWordStartX(page, "Centred") < a1Start + 2D * fiveColumns / 5D);
    }

    [Fact]
    public void SaveAsPdf_WrappedAndNumericCellsDoNotOverflow() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("NoOverflow");
        sheet.Cell(1, 1).Value(1234567890123.456);
        sheet.Cell(2, 1).Value(new DateTime(2026, 10, 27));
        sheet.Cell(2, 1).NumberFormat("yyyy-mm-dd");
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(6));
        using (PdfPigDocument pdf = OpenWorksheetPdf(document, CreateDeterministicFontOptions())) {
            string text = GetPageText(pdf.GetPage(1));
            Assert.DoesNotContain("1234567890123", text);
            Assert.DoesNotContain("2026-10-2", text);
            Assert.Contains("####", text);
        }

        using ExcelDocument wrappedDocument = ExcelDocument.Create();
        ExcelSheet wrappedSheet = wrappedDocument.AddSheet("Wrapped");
        wrappedSheet.Cell(1, 2).Value("Wrapped text stays inside its column");
        wrappedSheet.Cell(1, 2).WrapText();
        wrappedSheet.ColumnWidth(2, ExcelColumnWidth.Characters(14));
        using PdfPigDocument wrappedPdf = OpenWorksheetPdf(wrappedDocument, CreateDeterministicFontOptions());
        var words = wrappedPdf.GetPage(1).GetWords().ToArray();
        var first = Assert.Single(words, word => word.Text == "Wrapped");
        var last = Assert.Single(words, word => word.Text == "column");
        // Wrapped text breaks into lines inside its cell instead of overflowing.
        Assert.True(first.BoundingBox.Bottom > last.BoundingBox.Top);
    }

    [Fact]
    public void SaveAsPdf_NumericDisplaysFitBetweenTheSuppliedCellInsetsAndReportTheChange() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Inset numbers");
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(13));
        sheet.Cell(1, 1).Value(Math.PI);
        sheet.Cell(2, 1).Value(new DateTime(2026, 10, 27));
        sheet.Cell(2, 1).NumberFormat("yyyy-mm-dd");
        sheet.Cell(3, 1).Value(Math.PI);
        ExcelPdfExportOptions options = CreateDeterministicFontOptions();
        options.WorksheetCellInsets = (_, row, _) => row <= 2 ? (14D, 0D, 27D, 0D) : null;

        using var output = new MemoryStream();
        OfficeConversionReport report = document.SaveAsPdf(output, options);
        using var pdf = PdfPigDocument.Open(output.ToArray());
        var words = pdf.GetPage(1).GetWords().ToArray();

        const string fullNumber = "3.141592654";
        Assert.Single(words, word => word.Text == fullNumber);
        Assert.Single(words, word => word.Text.StartsWith("3.14", StringComparison.Ordinal) && word.Text.Length < fullNumber.Length);
        Assert.Single(words, word => word.Text.All(character => character == '#'));
        Assert.DoesNotContain(words, word => word.Text.Contains("2026", StringComparison.Ordinal));
        Assert.DoesNotContain(report.Diagnostics, diagnostic => diagnostic.Code == "table-cell-content-clipped");
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "worksheet-inset-number-display-approximated"
            && diagnostic.LossKind == OfficeConversionLossKind.Approximation);
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code == "worksheet-inset-number-display-omitted"
            && diagnostic.LossKind == OfficeConversionLossKind.Omission);
        Assert.Equal(Math.PI, sheet.Cell(1, 1).GetValue<double>());
    }

    [Fact]
    public void SaveAsPdf_GeneralNumbersRoundToElevenCharacters() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("General");
        sheet.Cell(1, 1).Value(Math.PI);
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(20));

        using PdfPigDocument pdf = OpenWorksheetPdf(document);
        Assert.Contains("3.141592654", GetPageText(pdf.GetPage(1)));
        Assert.DoesNotContain("3.14159265358979", GetPageText(pdf.GetPage(1)));
    }

    [Fact]
    public void SaveAsPdf_RowsWithoutStoredHeightGrowForLargeFonts() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Heights");
        sheet.Cell(1, 1).Value("Title");
        sheet.Cell(1, 1).FontSize(OfficeLength.Points(20));
        sheet.Cell(2, 1).Value("Body");

        using PdfPigDocument pdf = OpenWorksheetPdf(document);
        var words = pdf.GetPage(1).GetWords().ToArray();
        var title = Assert.Single(words, word => word.Text == "Title");
        var body = Assert.Single(words, word => word.Text == "Body");
        // A 20 pt row is about 27 pt tall; at the default 15 pt the title descends into row 2.
        double gap = title.BoundingBox.Bottom - body.BoundingBox.Bottom;
        Assert.InRange(gap, 13D, 20D);
        Assert.True(title.BoundingBox.Bottom - body.BoundingBox.Top > 1D);
    }

    [Fact]
    public void SaveAsPdf_WrappedRowsWithoutStoredHeightGrowForEveryLine() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Wrap");
        sheet.Cell(1, 1).Value("one two three four five six");
        sheet.Cell(1, 1).WrapText();
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(6));
        sheet.Cell(2, 1).Value("after");

        using PdfPigDocument pdf = OpenWorksheetPdf(document);
        string text = GetPageText(pdf.GetPage(1));
        foreach (string word in new[] { "one", "two", "three", "four", "five", "six", "after" }) {
            Assert.Contains(word, text);
        }

        var words = pdf.GetPage(1).GetWords().ToArray();
        var six = Assert.Single(words, word => word.Text == "six");
        var after = Assert.Single(words, word => word.Text == "after");
        Assert.True(six.BoundingBox.Bottom > after.BoundingBox.Top);
    }

    [Fact]
    public void SaveAsPdf_MergedTitleExtendingBeyondValuesIsNotClipped() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Merged");
        sheet.Cell(1, 1).Value("Quarterly sales against target");
        sheet.Cell(1, 1).FontSize(OfficeLength.Points(16));
        sheet.Range("A1:F1").Merge();
        sheet.Cell(2, 1).Value("Q1");
        sheet.Cell(2, 2).Value(42);

        using PdfPigDocument pdf = OpenWorksheetPdf(document);
        Assert.Contains("Quarterly sales against target", GetPageText(pdf.GetPage(1)));
    }

    [Fact]
    public void SaveAsPdf_UncachedFormulasShowCalculatedValues() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Formulas");
        sheet.Cell(1, 1).Value(2D);
        sheet.Cell(2, 1).Value(3D);
        sheet.Cell(3, 1).Formula("SUM(A1:A2)");
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(12));

        using PdfPigDocument pdf = OpenWorksheetPdf(document);
        string text = GetPageText(pdf.GetPage(1));
        Assert.DoesNotContain("SUM", text);
        Assert.Contains("5", text.Split(' '));
    }

    [Fact]
    public void SaveAsPdf_CustomNumberFormatKeepsLeadingZeros() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Formats");
        sheet.Cell(1, 1).Value(123D);
        sheet.Cell(1, 1).NumberFormat("000000");
        sheet.Cell(2, 1).Value(1234D);
        sheet.Cell(2, 1).NumberFormat("#,##0000000");
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(16));

        using PdfPigDocument pdf = OpenWorksheetPdf(document);
        string text = GetPageText(pdf.GetPage(1));
        Assert.Contains("000123", text);
        Assert.Contains("0,001,234", text);
    }

    [Fact]
    public void SaveAsPdf_EmptyWorkbookProducesBlankPageAndDiagnostic() {
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Empty");

        using var stream = new MemoryStream();
        OfficeConversionReport report = document.SaveAsPdf(stream);
        using PdfPigDocument pdf = PdfPigDocument.Open(stream.ToArray());
        Assert.Equal(1, pdf.NumberOfPages);
        Assert.Empty(pdf.GetPage(1).GetWords());
        Assert.Contains(report.Diagnostics, diagnostic => diagnostic.Code.Contains("workbook-empty", StringComparison.Ordinal));
    }
}
