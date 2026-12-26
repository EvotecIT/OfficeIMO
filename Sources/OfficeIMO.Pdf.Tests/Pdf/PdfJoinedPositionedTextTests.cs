using OfficeIMO.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfJoinedPositionedTextTests {
    [Theory]
    [InlineData("continues", 1)]
    [InlineData("gap", 2)]
    [InlineData("baseline", 2)]
    [InlineData("color", 2)]
    [InlineData("owner", 2)]
    [InlineData("link", 2)]
    [InlineData("dashes", 2)]
    [InlineData("scale", 2)]
    public void PositionedText_JoinsOnlyPiecesThatContinueTheSameText(string difference, int expected) {
        var options = new PdfCreateOptions { TaggedStructureMode = PdfTaggedStructureMode.CatalogMarkers };
        double firstWidth = PdfWriter.MeasurePositionedText(new PdfTextRun("alpha"), options)!.Value;
        double secondWidth = PdfWriter.MeasurePositionedText(new PdfTextRun("beta"), options)!.Value;
        PdfTextRun Second() => difference switch {
            "color" => new PdfTextRun("beta", color: OfficeColor.Red),
            "link" => new PdfTextRun("beta", linkUri: "https://example.com/"),
            "dashes" => new PdfTextRun("beta", underlineStyle: OfficeTextDecorationStyle.Dashed),
            _ => new PdfTextRun("beta")
        };

        byte[] pdf = Paint(options, canvas => {
            Piece(canvas, new PdfTextRun("alpha"), 20D, 20D, firstWidth, 1);
            Piece(canvas, Second(), 20D + firstWidth + (difference == "gap" ? 10D : 0D), difference == "baseline" ? 22D : 20D,
                secondWidth * (difference == "scale" ? 1.2D : 1D), difference == "owner" ? 2 : 1);
        });

        Assert.Equal(expected, Assert.Single(PdfReadDocument.Open(pdf).Pages).GetTextSpans()
            .Select(span => span.MarkedContentId).Distinct().Count());
    }

    [Fact]
    public void PositionedText_RulesReachAcrossAStretchedSpace() {
        var options = new PdfCreateOptions();
        double width = PdfWriter.MeasurePositionedText(new PdfTextRun("alpha"), options)!.Value;
        PdfTextRun Underlined(string text) => new(text, underline: true);

        byte[] pdf = Paint(options, canvas => {
            Piece(canvas, Underlined("alpha"), 20D, 20D, width, 1);
            Piece(canvas, Underlined(" "), 20D + width, 20D, 30D, 1);
            Piece(canvas, Underlined("alpha"), 50D + width, 20D, width, 1);
        });

        using var document = PdfPigDocument.Open(pdf);
        var rule = Assert.Single(document.GetPage(1).Paths, path => path.IsStroked).GetBoundingRectangle()!.Value;
        Assert.InRange(rule.Left, 19.95D, 20.05D);
        Assert.InRange(rule.Right, 50D + 2D * width - 0.05D, 50D + 2D * width + 0.05D);
    }

    private static byte[] Paint(PdfCreateOptions options, Action<PdfPageCanvas> paint) =>
        PdfDocument.Create(options).Canvas(paint).ToBytes();

    private static void Piece(PdfPageCanvas canvas, PdfTextRun run, double x, double y, double advance, long owner) =>
        canvas.PositionedText(new[] { run }, PdfCanvasTextStructureRole.Span, x, y, advance, 14D, advanceWidth: advance, logicalOrder: owner);
}
