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
        PdfTableCell[][] rows = Enumerable.Range(0, 4)
            .Select(_ => new[] { new PdfTableCell(Array.Empty<PdfTextRun>(), null, blocks: new IPdfBlock[] { Paragraph($"Row{_}Marker") }) })
            .ToArray();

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
        document.Header(_ => _.Content(content => content.Table(Rows(2), style: style), global::OfficeIMO.OfficeLength.Points(40)));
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

    private static string[][] Rows(int count) =>
        Enumerable.Range(0, count).Select(_ => new[] { $"Row{_}Marker" }).ToArray();

    private static PdfPigDocument Open(PdfDocument document) => PdfPigDocument.Open(document.ToBytes());

    private static RichParagraphBlock Paragraph(string text) =>
        new(new[] { PdfTextRun.Create(text) }, OfficeAlignment.Left, null, new PdfParagraphStyle {
            FontSize = global::OfficeIMO.OfficeLength.Points(8D), LineHeight = 1D,
            SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D)
        });

    private static PdfTableStyle Style() => new() {
        FontSize = global::OfficeIMO.OfficeLength.Points(8D), LineHeight = 1D,
        CellPaddingX = global::OfficeIMO.OfficeLength.Points(2D), CellPaddingY = global::OfficeIMO.OfficeLength.Points(2D),
        BorderColor = global::OfficeIMO.OfficeColor.Black, BorderWidth = global::OfficeIMO.OfficeLength.Points(.5D), HeaderRowCount = 0,
        SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D)
    };

    private static PdfCreateOptions Options() => new() {
        PageSetup = {
            Size = new PdfPageSize(global::OfficeIMO.OfficeLength.Points(320D), global::OfficeIMO.OfficeLength.Points(400D)),
            Margins = {
                Left = global::OfficeIMO.OfficeLength.Points(20D), Right = global::OfficeIMO.OfficeLength.Points(20D),
                Top = global::OfficeIMO.OfficeLength.Points(60D), Bottom = global::OfficeIMO.OfficeLength.Points(20D)
            }
        },
        DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(8D)
    };
}
