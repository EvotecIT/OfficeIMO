using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfTableRowPageBreakTests {
    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void LaterRowStartsANewPage(bool repeatedHeader, bool keepTogether) {
        PdfTableStyle style = Style();
        if (repeatedHeader) {
            style.HeaderRowCount = 1;
            style.RepeatHeaderRowCount = 1;
        }
        style.KeepTogether = keepTogether;
        style.RowPageBreakBefore = new[] { false, false, true, false };

        using PdfPigDocument pdf = Open(PdfDocument.Create(Options())
            .Paragraph(_ => _.AddText("IntroMarker"))
            .Table(Rows(4), style: style));

        Assert.Equal(2, pdf.NumberOfPages);
        string first = pdf.GetPage(1).Text;
        string second = pdf.GetPage(2).Text;
        Assert.Contains("IntroMarker", first);
        Assert.Contains("Row1Marker", first);
        Assert.DoesNotContain("Row2Marker", first);
        Assert.Contains("Row2Marker", second);
        Assert.Contains("Row3Marker", second);
        Assert.Equal(repeatedHeader, second.Contains("Row0Marker"));
    }

    [Fact]
    public void ConsecutiveRowsEachStartAPage() {
        PdfTableStyle style = Style();
        style.RowPageBreakBefore = new[] { false, true, true, false };

        using PdfPigDocument pdf = Open(PdfDocument.Create(Options()).Table(Rows(4), style: style));

        Assert.Equal(3, pdf.NumberOfPages);
        Assert.Contains("Row0Marker", pdf.GetPage(1).Text);
        Assert.DoesNotContain("Row1Marker", pdf.GetPage(1).Text);
        Assert.Contains("Row1Marker", pdf.GetPage(2).Text);
        Assert.DoesNotContain("Row2Marker", pdf.GetPage(2).Text);
        Assert.Contains("Row2Marker", pdf.GetPage(3).Text);
        Assert.Contains("Row3Marker", pdf.GetPage(3).Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void FirstRowMovesTheWholeTable(bool keepTogether) {
        PdfTableStyle style = Style();
        style.KeepTogether = keepTogether;
        style.RowPageBreakBefore = new[] { true };

        using PdfPigDocument pdf = Open(PdfDocument.Create(Options())
            .Paragraph(_ => _.AddText("IntroMarker"))
            .Table(Rows(4), style: style));

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("IntroMarker", pdf.GetPage(1).Text);
        Assert.DoesNotContain("Row0Marker", pdf.GetPage(1).Text);
        Assert.Contains("Row0Marker", pdf.GetPage(2).Text);
        Assert.Contains("Row3Marker", pdf.GetPage(2).Text);
    }

    [Fact]
    public void FirstRowAtThePageTopAddsNoPage() {
        PdfTableStyle style = Style();
        style.RowPageBreakBefore = new[] { true };

        using PdfPigDocument pdf = Open(PdfDocument.Create(Options()).Table(Rows(2), style: style));

        Assert.Equal(1, pdf.NumberOfPages);
        Assert.Contains("Row0Marker", pdf.GetPage(1).Text);
    }

    // Cells holding blocks, such as nested tables, lay out through fragment planning rather than the text-row flow.
    [Theory]
    [InlineData(2, false)]
    [InlineData(2, true)]
    [InlineData(0, false)]
    public void RowOfBlockCellsStartsANewPage(int breakRow, bool keepTogether) {
        PdfTableStyle style = Style();
        style.KeepTogether = keepTogether;
        var breaks = new bool[4];
        breaks[breakRow] = true;
        style.RowPageBreakBefore = breaks;
        PdfTableCell[][] rows = BlockRows(4);

        using PdfPigDocument pdf = Open(PdfDocument.Create(Options())
            .Paragraph(_ => _.AddText("IntroMarker"))
            .Table(rows, style: style));

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("IntroMarker", pdf.GetPage(1).Text);
        Assert.DoesNotContain($"Row{breakRow}Marker", pdf.GetPage(1).Text);
        Assert.Contains($"Row{breakRow}Marker", pdf.GetPage(2).Text);
        Assert.Contains("Row3Marker", pdf.GetPage(2).Text);
    }

    // Row 3 starts the second batch of three; row 4 sits inside it.
    [Theory]
    [InlineData(3)]
    [InlineData(4)]
    public void DeferredTableRowStartsANewPage(int breakRow) {
        PdfTableStyle style = Style();
        var breaks = new bool[6];
        breaks[breakRow] = true;
        style.RowPageBreakBefore = breaks;
        var document = PdfDocument.Create(Options());
        document.Compose(_ => _.Page(page => page.Content(content => {
            content.Paragraph(paragraph => paragraph.AddText("IntroMarker"));
            content.DeferredTable(() => Rows(6), batchSize: 3, style: style);
        })));

        using PdfPigDocument pdf = Open(document);

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains($"Row{breakRow - 1}Marker", pdf.GetPage(1).Text);
        Assert.DoesNotContain($"Row{breakRow}Marker", pdf.GetPage(1).Text);
        Assert.Contains($"Row{breakRow}Marker", pdf.GetPage(2).Text);
        Assert.Contains("Row5Marker", pdf.GetPage(2).Text);
    }

    // Headers and footers have no pages to break.
    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    public void HeaderTableIgnoresRowPageBreaks(int breakRow) {
        PdfTableStyle style = Style();
        var breaks = new bool[2];
        breaks[breakRow] = true;
        style.RowPageBreakBefore = breaks;
        var document = PdfDocument.Create(Options());
        document.Header(_ => _.Content(content => content.Table(Rows(2), new PdfTableOptions { Style = style }), global::OfficeIMO.OfficeLength.Points(40)));
        document.Paragraph(_ => _.AddText("BodyMarker"));

        using PdfPigDocument pdf = Open(document);

        Assert.Equal(1, pdf.NumberOfPages);
        Assert.Contains("Row1Marker", pdf.GetPage(1).Text);
        Assert.Contains("BodyMarker", pdf.GetPage(1).Text);
    }

    [Fact]
    public void BreaksBeyondTheLastRowAreRejected() {
        PdfTableStyle style = Style();
        style.RowPageBreakBefore = new[] { false, false, true };

        var document = PdfDocument.Create(Options()).Table(Rows(2), style: style);

        ArgumentException error = Assert.Throws<ArgumentException>(() => document.ToBytes());
        Assert.Contains("page breaks", error.Message);
    }

    [Fact]
    public void CloneCopiesTheBreaks() {
        PdfTableStyle style = Style();
        style.RowPageBreakBefore = new[] { false, true };

        PdfTableStyle clone = style.Clone();

        Assert.Equal(new[] { false, true }, clone.RowPageBreakBefore);
        Assert.NotSame(style.RowPageBreakBefore, clone.RowPageBreakBefore);
    }

    [Fact]
    public void RowInAColumnStartsANewPage() {
        PdfTableStyle style = Style();
        style.RowPageBreakBefore = new[] { false, true };

        using PdfPigDocument pdf = Open(PdfDocument.Create(ShortPage(400D))
            .Columns(_ => _.Table(Rows(2), new PdfTableOptions { Style = style }),
                new PdfMultiColumnOptions { ColumnCount = 2, Gap = global::OfficeIMO.OfficeLength.Points(12D), BalanceLastPage = false }));

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("Row0Marker", pdf.GetPage(1).Text);
        Assert.Contains("Row1Marker", pdf.GetPage(2).Text);
    }

    [Fact]
    public void KeptTableTallerThanAPageSplitsAtTheBreak() {
        PdfTableStyle style = Style();
        style.KeepTogether = true;
        style.FixedRowHeights = FixedRows(60D, 60D);
        style.RowPageBreakBefore = new[] { false, true };

        using PdfPigDocument pdf = Open(PdfDocument.Create(ShortPage(100D)).Table(Rows(2), style: style));

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("Row1Marker", pdf.GetPage(2).Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void KeptTableThatBreaksLaterStartsBelowEarlierContent(bool keepWithNext) {
        PdfTableStyle style = Style();
        style.KeepTogether = !keepWithNext;
        style.KeepWithNext = keepWithNext;
        style.FixedRowHeights = FixedRows(30D, 30D);
        style.RowPageBreakBefore = new[] { false, true };

        using PdfPigDocument pdf = Open(PdfDocument.Create(ShortPage(100D))
            .Table(new[] { new[] { "FirstTableMarker" } }, style: FixedRowStyle(60D))
            .Table(Rows(2), style: style)
            .Paragraph(_ => _.AddText("NextMarker")));

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("Row0Marker", pdf.GetPage(1).Text);
        Assert.Contains("Row1Marker", pdf.GetPage(2).Text);
        Assert.Contains("NextMarker", pdf.GetPage(2).Text);
    }

    [Fact]
    public void RowKeptWithARowThatStartsANewPageStaysBelowEarlierContent() {
        PdfTableStyle style = Style();
        style.FixedRowHeights = FixedRows(30D, 30D);
        style.RowPageBreakBefore = new[] { false, true };
        style.RowKeepWithNext = new[] { true, false };

        using PdfPigDocument pdf = Open(PdfDocument.Create(ShortPage(100D))
            .Table(new[] { new[] { "FirstTableMarker" } }, style: FixedRowStyle(60D))
            .Table(Rows(2), style: style));

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("Row0Marker", pdf.GetPage(1).Text);
        Assert.Contains("Row1Marker", pdf.GetPage(2).Text);
    }

    // The page has room for both rows but not for the padding below the last one.
    [Theory]
    [InlineData(5D, 1)]
    [InlineData(20D, 2)]
    public void RowKeptWithTheLastRowMovesWithItWhenThePaddingBelowDoesNotFit(double padding, int expectedPage) {
        PdfTableStyle style = Style();
        style.FixedRowHeights = FixedRows(20D, 20D, 20D);
        style.RowKeepWithNext = new[] { false, true, false };
        var panel = new PdfPanelStyle {
            Padding = new OfficeInsets(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(padding)),
            SpacingBefore = OfficeLength.Zero, SpacingAfter = OfficeLength.Zero, RepeatFragmentDecoration = false
        };

        using PdfPigDocument pdf = Open(PdfDocument.Create(ShortPage(100D))
            .Table(new[] { new[] { "FirstTableMarker" } }, style: FixedRowStyle(30D))
            .Panel(_ => _.Table(Rows(3), new PdfTableOptions { Style = style }), panel));

        Assert.Equal(expectedPage, pdf.NumberOfPages);
        Assert.Contains("Row0Marker", pdf.GetPage(1).Text);
        Assert.Contains("Row1Marker", pdf.GetPage(expectedPage).Text);
        Assert.Contains("Row2Marker", pdf.GetPage(expectedPage).Text);
    }

    [Fact]
    public void HeadingKeptWithATableThatBreaksLaterStaysBelowEarlierContent() {
        PdfTableStyle style = Style();
        style.KeepTogether = true;
        style.FixedRowHeights = FixedRows(30D, 30D);
        style.RowPageBreakBefore = new[] { false, true };

        using PdfPigDocument pdf = Open(PdfDocument.Create(ShortPage(100D))
            .Table(new[] { new[] { "FirstTableMarker" } }, style: FixedRowStyle(40D))
            .Paragraph(_ => _.AddText("HeadingMarker"), style: new PdfParagraphStyle { KeepWithNext = true })
            .Table(Rows(2), style: style));

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("HeadingMarker", pdf.GetPage(1).Text);
        Assert.Contains("Row0Marker", pdf.GetPage(1).Text);
        Assert.Contains("Row1Marker", pdf.GetPage(2).Text);
    }

    [Fact]
    public void FirstPageRowMinimumStopsAtTheBreak() {
        PdfTableStyle style = Style();
        style.FixedRowHeights = FixedRows(30D, 30D);
        style.RowPageBreakBefore = new[] { false, true };
        Assert.Equal(2, style.MinimumBodyRowsOnFirstPage);

        using PdfPigDocument pdf = Open(PdfDocument.Create(ShortPage(100D))
            .Table(new[] { new[] { "FirstTableMarker" } }, style: FixedRowStyle(60D))
            .Table(Rows(2), style: style));

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("Row0Marker", pdf.GetPage(1).Text);
        Assert.Contains("Row1Marker", pdf.GetPage(2).Text);
    }

    [Fact]
    public void RepeatedHeaderStaysAboveABodyRowThatStartsANewPage() {
        PdfTableStyle style = Style();
        style.HeaderRowCount = 1;
        style.RepeatHeaderRowCount = 1;
        style.FixedRowHeights = FixedRows(12D, 30D);
        style.RowPageBreakBefore = new[] { false, true };

        using PdfPigDocument pdf = Open(PdfDocument.Create(ShortPage(100D))
            .Table(new[] { new[] { "FirstTableMarker" } }, style: FixedRowStyle(80D))
            .Table(Rows(2), style: style));

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("Row0Marker", pdf.GetPage(1).Text);
        Assert.Contains("Row0Marker", pdf.GetPage(2).Text);
        Assert.Contains("Row1Marker", pdf.GetPage(2).Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LastPageRowMinimumStopsAtAFooterBreak(bool blockCells) {
        PdfTableStyle style = Style();
        style.FooterRowCount = 1;
        style.MinimumBodyRowsOnFirstPage = 0;
        style.MinimumBodyRowsOnLastPage = 1;
        style.RowMinHeights = FixedRows(30D, 30D);
        style.RowPageBreakBefore = new[] { false, true };
        PdfDocument document = PdfDocument.Create(ShortPage(100D))
            .Table(new[] { new[] { "FirstTableMarker" } }, style: FixedRowStyle(50D));
        document = blockCells ? document.Table(BlockRows(2), style: style) : document.Table(Rows(2), style: style);

        using PdfPigDocument pdf = Open(document);

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("Row0Marker", pdf.GetPage(1).Text);
        Assert.Contains("Row1Marker", pdf.GetPage(2).Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void KeepWithNextLeavesTheRowsBeforeALaterBreakInPlace(bool blockCells) {
        PdfTableStyle style = Style();
        style.KeepWithNext = true;
        style.RowMinHeights = FixedRows(30D, 30D);
        style.RowPageBreakBefore = new[] { false, true };
        PdfDocument document = PdfDocument.Create(ShortPage(100D))
            .Table(new[] { new[] { "FirstTableMarker" } }, style: FixedRowStyle(60D));
        document = blockCells ? document.Table(BlockRows(2), style: style) : document.Table(Rows(2), style: style);

        using PdfPigDocument pdf = Open(document.Paragraph(_ => _.AddText("AfterMarker")));

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("Row0Marker", pdf.GetPage(1).Text);
        Assert.Contains("Row1Marker", pdf.GetPage(2).Text);
        Assert.Contains("AfterMarker", pdf.GetPage(2).Text);
    }

    [Fact]
    public void LastPageRowMinimumStopsAtTheBreak() {
        PdfTableStyle style = Style();
        style.FixedRowHeights = FixedRows(40D, 40D, 40D);
        style.RowPageBreakBefore = new[] { false, false, true };
        Assert.Equal(2, style.MinimumBodyRowsOnLastPage);

        using PdfPigDocument pdf = Open(PdfDocument.Create(ShortPage(100D)).Table(Rows(3), style: style));

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("Row1Marker", pdf.GetPage(1).Text);
        Assert.Contains("Row2Marker", pdf.GetPage(2).Text);
    }

    [Fact]
    public void PageFooterClosesTheFragmentBeforeTheBreak() {
        PdfTableStyle style = Style();
        style.FixedRowHeights = FixedRows(40D, 40D, 5D);
        style.RowPageBreakBefore = new[] { false, false, true };
        style.PageSummary = new PdfTablePageSummary();
        style.PageSummary.Sum("amount", 1);
        style.PageSummary.AddPageFooterRow("FooterMarker", "CF[{running:amount}]");
        string[][] rows = Enumerable.Range(0, 3).Select(_ => new[] { $"Row{_}Marker", "1" }).ToArray();

        using PdfPigDocument pdf = PdfPigDocument.Open(PdfDocument.Create(ShortPage(88D)).Table(rows, style: style)
            .ToBytes(new PdfSaveOptions { LossPolicy = global::OfficeIMO.OfficeLossPolicy.Report }));

        Assert.True(pdf.NumberOfPages > 1);
        for (int page = 1; page < pdf.NumberOfPages; page++)
            Assert.Contains("FooterMarker", pdf.GetPage(page).Text);
    }

    private static PdfTableCell[][] BlockRows(int count) => Enumerable.Range(0, count)
        .Select(_ => new[] { new PdfTableCell(Array.Empty<PdfTextRun>(), null, blocks: new IPdfBlock[] { Paragraph($"Row{_}Marker") }) })
        .ToArray();

    private static string[][] Rows(int count) =>
        Enumerable.Range(0, count).Select(_ => new[] { $"Row{_}Marker" }).ToArray();

    private static List<global::OfficeIMO.OfficeLength?> FixedRows(params double[] heights) =>
        heights.Select(_ => (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(_)).ToList();

    private static PdfTableStyle FixedRowStyle(double height) {
        PdfTableStyle style = Style();
        style.FixedRowHeights = FixedRows(height);
        return style;
    }

    private static PdfPigDocument Open(PdfDocument document) => PdfPigDocument.Open(document.ToBytes());

    private static RichParagraphBlock Paragraph(string text) =>
        new(new[] { PdfTextRun.Create(text) }, OfficeAlignment.Left, null, new PdfParagraphStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(8D), LineHeight = 1D,
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D)
        });

    private static PdfTableStyle Style() => new() {
        FontSize = global::OfficeIMO.OfficeLength.Points(8D), LineHeight = 1D,
        CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(2D), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(2D), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(2D), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(2D),
        BorderColor = global::OfficeIMO.OfficeColor.Black, BorderWidth = global::OfficeIMO.OfficeLength.Points(.5D), HeaderRowCount = 0,
        SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D)
    };

    private static PdfCreateOptions Options() => new() {
        PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320D), global::OfficeIMO.OfficeLength.Points(400D)),
            Margins = {
                Left = global::OfficeIMO.OfficeLength.Points(20D), Right = global::OfficeIMO.OfficeLength.Points(20D),
                Top = global::OfficeIMO.OfficeLength.Points(60D), Bottom = global::OfficeIMO.OfficeLength.Points(20D)
            }
        },
        DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(8D)
    };

    private static PdfCreateOptions ShortPage(double contentHeight) => new() {
        PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320D), global::OfficeIMO.OfficeLength.Points(contentHeight + 40D)),
            Margins = {
                Left = global::OfficeIMO.OfficeLength.Points(20D), Right = global::OfficeIMO.OfficeLength.Points(20D),
                Top = global::OfficeIMO.OfficeLength.Points(20D), Bottom = global::OfficeIMO.OfficeLength.Points(20D)
            }
        },
        DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(8D)
    };
}
