using OfficeIMO.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfColumnPartialPageTableTests {
    [Theory]
    [InlineData(13, false)]
    [InlineData(13, true)]
    [InlineData(21, false)]
    [InlineData(43, false)]
    public void Columns_ContinuingTableUsesTheAvailableFullPhysicalPageForCellKeepRules(int lines, bool keepTogether) {
        using var pdf = PdfPigDocument.Open(Render(lines, keepTogether, TableStyle()));
        int finalPage = lines == 43 ? 3 : 2;
        int leftLast = keepTogether ? 13 : lines == 43 ? 42 : lines == 21 ? 15 : 11;
        Assert.Equal(finalPage, pdf.NumberOfPages);
        if (keepTogether) Assert.DoesNotContain(pdf.GetPage(1).GetWords(), word => word.Text.StartsWith("Cell", StringComparison.Ordinal));
        else Assert.InRange(X(pdf, 1, "Cell008"), 259.9, 260.1);
        Assert.InRange(X(pdf, finalPage, $"Cell{leftLast:D3}"), 39.9, 40.1);
        if (!keepTogether) Assert.InRange(X(pdf, finalPage, $"Cell{leftLast + 1:D3}"), 259.9, 260.1);
        Assert.InRange(X(pdf, finalPage, "AfterColumns"), 39.9, 40.1);
        AssertMarkers(pdf, lines);
    }

    [Theory]
    [InlineData("minimum-row")]
    [InlineData("fixed-row")]
    [InlineData("caption")]
    [InlineData("kept-table")]
    [InlineData("unsplittable-row")]
    public void Columns_TableThatFitsAFullPageMovesPastPartialFramesInsteadOfThrowing(string constraint) {
        var style = TableStyle();
        if (constraint == "minimum-row") style.RowMinHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(260) };
        if (constraint == "fixed-row") style.FixedRowHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(260) };
        if (constraint == "caption") {
            style.RowMinHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(260) };
            style.Caption = "TableCaption"; style.CaptionFontSize = global::OfficeIMO.OfficeLength.Points(12); style.CaptionSpacingAfter = global::OfficeIMO.OfficeLength.Points(0);
        }
        if (constraint == "kept-table") style.KeepTogether = true;
        if (constraint == "unsplittable-row") style.RowAllowBreakAcrossPages = new List<bool?> { false };
        int lines = constraint is "minimum-row" or "fixed-row" or "caption" ? 1 : 13;
        using var pdf = PdfPigDocument.Open(Render(lines, false, style));
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.DoesNotContain(pdf.GetPage(1).GetWords(), word => word.Text.StartsWith("Cell", StringComparison.Ordinal));
        Assert.InRange(X(pdf, 2, "Cell001"), 39.9, 40.1);
        Assert.InRange(X(pdf, 2, $"Cell{lines:D3}"), 39.9, 40.1);
        Assert.InRange(X(pdf, 2, "AfterColumns"), 39.9, 40.1);
        AssertMarkers(pdf, lines);
        if (constraint == "caption") Assert.Single(pdf.GetPage(2).GetWords(), word => word.Text == "TableCaption");
    }

    [Fact]
    public void Columns_VisibleMergedCellSpanMovesTogetherToTheFullPhysicalPage() {
        var style = TableStyle();
        style.FixedRowHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(130), global::OfficeIMO.OfficeLength.Points(130) };
        var viewport = new PdfTableCell("MergedCell", rowSpan: 2)
            .WithViewport(new PdfTableCellViewport(global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(260), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(260)));
        using var pdf = PdfPigDocument.Open(RenderTable(new[] {
            new[] { viewport, new PdfTableCell("FirstRow") }, new[] { new PdfTableCell("SecondRow") }
        }, style));
        Assert.Equal(2, pdf.NumberOfPages);
        foreach (string marker in new[] { "MergedCell", "FirstRow", "SecondRow" }) {
            Assert.DoesNotContain(pdf.GetPage(1).GetWords(), word => word.Text == marker);
            Assert.Single(pdf.GetPage(2).GetWords(), word => word.Text == marker);
        }
        Assert.InRange(X(pdf, 2, "MergedCell"), 39.9, 40.1);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Columns_TableCapacityIncludesPaddingOutsideTheColumnsAndRejectsAnImpossibleRetry(bool keepTable) {
        var style = TableStyle();
        style.RowMinHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(310) };
        style.KeepTogether = keepTable;
        var options = new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(500), global::OfficeIMO.OfficeLength.Points(400)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Bottom = global::OfficeIMO.OfficeLength.Points(40) }
        }, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12), MaxGeneratedPages = 3 };
        var document = PdfDocument.Create(options).Container(content => {
            content.Paragraph(p => p.AddText("Prelude"), style: ParagraphStyle());
            content.Columns(columns => columns.Table(new[] { new[] { new PdfTableCell("TooTall") } }, new PdfTableOptions { Style = style }),
                new PdfMultiColumnOptions { Gap = global::OfficeIMO.OfficeLength.Points(20) });
        }, new PdfPanelStyle { Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(20))});
        ArgumentException error = Assert.Throws<ArgumentException>(() => document.ToBytes());
        Assert.Contains("height", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Columns_FittingHeaderAndMinimumBodyGroupMovesBeforePaintingTheHeader() {
        var style = TableStyle();
        style.HeaderRowCount = 1; style.MinimumBodyRowsOnFirstPage = 1;
        style.RowMinHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(260) };
        using var pdf = PdfPigDocument.Open(RenderTable(new[] {
            new[] { new PdfTableCell("Header") }, new[] { new PdfTableCell("Body") }
        }, style));
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.DoesNotContain(pdf.GetPage(1).GetWords(), word => word.Text == "Header");
        Assert.DoesNotContain(pdf.GetPage(1).GetWords(), word => word.Text == "Body");
        Assert.Single(pdf.GetPage(2).GetWords(), word => word.Text == "Header");
        Assert.Single(pdf.GetPage(2).GetWords(), word => word.Text == "Body");
    }

    [Fact]
    public void Columns_TableThatFitsThePaddedPhysicalPageStillAdvancesAndRendersOnce() {
        var style = TableStyle(); style.RowMinHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(290) }; style.KeepTogether = true;
        using var pdf = PdfPigDocument.Open(PdfDocument.Create(new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(500), global::OfficeIMO.OfficeLength.Points(400)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Bottom = global::OfficeIMO.OfficeLength.Points(40) }
        }, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(12), MaxGeneratedPages = 3 })
            .Container(outer => outer.Panel(inner => {
                inner.Paragraph(p => p.AddText("Prelude"), style: ParagraphStyle());
                inner.Columns(columns => columns.Table(new[] { new[] { new PdfTableCell("FittingCell") } }, new PdfTableOptions { Style = style }),
                    new PdfMultiColumnOptions { Gap = global::OfficeIMO.OfficeLength.Points(20) });
            }, new PdfPanelStyle { Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(10), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(10))}), new PdfPanelStyle { Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(20), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(20))}).ToBytes());
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.DoesNotContain(pdf.GetPage(1).GetWords(), word => word.Text == "FittingCell");
        Assert.Single(pdf.GetPage(2).GetWords(), word => word.Text == "FittingCell");
        Assert.InRange(X(pdf, 2, "FittingCell"), 39.9, 40.1);
        Assert.All(pdf.GetPage(2).Letters, letter => Assert.True(letter.BoundingBox.Bottom >= 40));
    }

    private static byte[] Render(int lines, bool keepTogether, PdfTableStyle style) {
        var runs = new[] { PdfTextRun.Create(string.Join("\n", Enumerable.Range(1, lines).Select(index => $"Cell{index:D3}"))) };
        var cell = new PdfTableCell(runs, new[] { new PdfTableCellParagraph(runs, fontSize: global::OfficeIMO.OfficeLength.Points(12),
            lineSpacing: PdfLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(20)), widowControl: false, keepTogether: keepTogether) });
        return RenderTable(new[] { new[] { cell } }, style);
    }
    private static byte[] RenderTable(PdfTableCell[][] rows, PdfTableStyle style) =>
        PdfDocument.Create(new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(500), global::OfficeIMO.OfficeLength.Points(400)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(40), Bottom = global::OfficeIMO.OfficeLength.Points(40) }
        }, DefaultFontSize=global::OfficeIMO.OfficeLength.Points(12) })
            .Paragraph(p => p.AddText(string.Join("\n", Enumerable.Range(1, 12).Select(index => $"Before{index:D3}"))), style: ParagraphStyle())
            .Columns(content => content.Table(rows, new PdfTableOptions { Style = style }),
                new PdfMultiColumnOptions { Gap=global::OfficeIMO.OfficeLength.Points(20), BalanceTableRowLines=true })
            .Paragraph(p => p.AddText("AfterColumns"), style: ParagraphStyle()).ToBytes();
    private static double X(PdfPigDocument pdf, int page, string marker) =>
        pdf.GetPage(page).GetWords().Single(word => word.Text == marker).BoundingBox.Left;
    private static void AssertMarkers(PdfPigDocument pdf, int count) {
        var words = Enumerable.Range(1, pdf.NumberOfPages).SelectMany(page => pdf.GetPage(page).GetWords()).ToArray();
        foreach (int index in Enumerable.Range(1, count)) Assert.Single(words, word => word.Text == $"Cell{index:D3}");
        foreach (int index in Enumerable.Range(1, 12)) Assert.Single(words, word => word.Text == $"Before{index:D3}");
        Assert.Single(words, word => word.Text == "AfterColumns");
    }
    private static PdfParagraphStyle ParagraphStyle() => new() { LineSpacing=OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(20)),
        SpacingBefore=global::OfficeIMO.OfficeLength.Points(0), SpacingAfter=global::OfficeIMO.OfficeLength.Points(0), WidowControl=false };
    private static PdfTableStyle TableStyle() => new() { HeaderRowCount=0, CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(0), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(0), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(0), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(0),
        FontSize=global::OfficeIMO.OfficeLength.Points(12), LineHeight=20D/12D, BorderWidth=global::OfficeIMO.OfficeLength.Points(0), RowSeparatorWidth=global::OfficeIMO.OfficeLength.Points(0), SpacingBefore=global::OfficeIMO.OfficeLength.Points(0), SpacingAfter=global::OfficeIMO.OfficeLength.Points(0),
        MinimumBodyRowsOnFirstPage=0, MinimumBodyRowsOnLastPage=0 };
}
