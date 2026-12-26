using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfLayoutPageOverlayTests {
    [Theory]
    [InlineData(1D)]
    [InlineData(0.75D)]
    public void Overlay_DrawsTranslucentEffectItems(double contentScale) {
        var overlayCanvas = new PdfPageCanvas();
        overlayCanvas.Effect(OfficeTransform.Identity, 0.5D, canvas =>
            canvas.Text("Faded balloon", OfficeLength.Points(400), OfficeLength.Points(100), OfficeLength.Points(150), OfficeLength.Points(20)));
        var options = new PdfCreateOptions {
            PageOverlay = _ => new PdfPageOverlay(contentScale, 0D, 0D, overlayCanvas.Items)
        };

        byte[] bytes = PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddText("Body text")).ToBytes();

        string text = PdfReadDocument.Open(bytes).Pages[0].ExtractText();
        Assert.Contains("Faded balloon", text, StringComparison.Ordinal);
        Assert.DoesNotContain("OIMO_EFFECT_GROUP", PdfEncoding.Latin1GetString(bytes), StringComparison.Ordinal);
    }

    [Fact]
    public void Overlay_IsRetainedThroughThePageContentStore() {
        var overlayCanvas = new PdfPageCanvas();
        for (int index = 0; index < 40; index++) {
            overlayCanvas.Text("Balloon line " + index, OfficeLength.Points(420), OfficeLength.Points(40 + index * 12),
                OfficeLength.Points(150), OfficeLength.Points(12));
        }

        long withoutOverlay = PeakRetainedPageContent(new PdfCreateOptions());
        long withOverlay = PeakRetainedPageContent(new PdfCreateOptions {
            PageOverlay = _ => new PdfPageOverlay(0.8D, 0D, 0D, overlayCanvas.Items)
        });
        long spilled = PeakRetainedPageContent(new PdfCreateOptions {
            PageContentMemoryLimitBytes = 0,
            PageOverlay = _ => new PdfPageOverlay(0.8D, 0D, 0D, overlayCanvas.Items)
        }, expectedText: "Balloon line 39");

        Assert.True(withOverlay > withoutOverlay, $"Overlay content was not retained in the page-content store ({withOverlay} <= {withoutOverlay}).");
        Assert.Equal(0, spilled);
    }

    [Fact]
    public void AnchoredPreservedSpaceInATableCell_ReachesTheOverlay() {
        var anchors = new List<PdfLayoutAnchorRectangle>();
        var options = new PdfCreateOptions {
            TextWhitespaceMode = PdfTextWhitespaceMode.Preserve,
            PageOverlay = context => {
                anchors.AddRange(context.Anchors);
                return null;
            }
        };
        var cell = PdfTableCell.RichTextCell(new[] {
            PdfTextRun.Create("Alpha"),
            PdfTextRun.Create(" ").WithLayoutAnchor("space"),
            PdfTextRun.Create("Beta")
        });

        PdfDocument.Create(options).Table(new[] { new[] { cell } }).ToBytes();

        PdfLayoutAnchorRectangle space = Assert.Single(anchors, anchor => anchor.Anchor == "space");
        Assert.True(space.Right - space.Left > 1D, $"Anchor width {space.Right - space.Left} does not cover the space.");
    }

    // The line an anchor stands on is higher than its text and turns and scales with it.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AnchorInATransformedCanvas_ReportsItsTransformedLine(bool turned) {
        PdfLayoutAnchorRectangle Anchor(OfficeTransform transform) {
            var anchors = new List<PdfLayoutAnchorRectangle>();
            var options = new PdfCreateOptions { PageOverlay = context => { anchors.AddRange(context.Anchors); return null; } };
            PdfDocument.Create(options).Canvas(page => page.Effect(transform, 1D, canvas => canvas.TextBox(new[] { PdfTextRun.Create("Alpha").WithLayoutAnchor("a") },
                OfficeLength.Points(100), OfficeLength.Points(100), OfficeLength.Points(200), OfficeLength.Points(100),
                new PdfCanvasTextBoxStyle { LineHeight = OfficeLength.Points(40D) }))).ToBytes();
            return Assert.Single(anchors);
        }
        PdfLayoutAnchorRectangle plain = Anchor(OfficeTransform.Identity);
        PdfLayoutAnchorRectangle changed = Anchor(turned ? new OfficeTransform(0D, 1D, -1D, 0D, 400D, 0D) : OfficeTransform.Scale(0.5D, 0.5D));
        double height = plain.LineBottom - plain.LineTop, width = plain.Right - plain.Left;
        Assert.True(height > plain.Bottom - plain.Top + 5D);
        Assert.Equal(turned ? width : height / 2D, changed.LineBottom - changed.LineTop, 2);
        Assert.Equal(turned ? 0D : (plain.Top - plain.LineTop) / 2D, changed.Top - changed.LineTop, 2);
    }

    // The anchor of an empty paragraph has no width, and so no height once its box is turned by 90 degrees.
    [Theory]
    [InlineData(1D)]
    [InlineData(-1D)]
    public void AnchorOfAnEmptyLineInATurnedCanvas_KeepsItsPlace(double turn) {
        var anchors = new List<PdfLayoutAnchorRectangle>();
        var options = new PdfCreateOptions { PageOverlay = context => { anchors.AddRange(context.Anchors); return null; } };
        var line = new SpacerBlock(20D) { IsEmptyLine = true, FitHeight = 20D, LayoutAnchor = ("a", 0D) };
        PdfDocument.Create(options).Canvas(page => page.Effect(new OfficeTransform(0D, turn, -turn, 0D, 300D, 300D), 1D, canvas =>
            canvas.PlacedFlow(new IPdfBlock[] { line }, 10D, 10D, 100D, 50D, 0D, 0D, 100D, 50D))).ToBytes();

        PdfLayoutAnchorRectangle place = Assert.Single(anchors);
        Assert.Equal(300D + turn * 10D, place.Top, 2);
        Assert.Equal(20D, place.Right - place.Left, 2);
    }

    // A word over three lines: what an anchor marks at the start or the end of its run stays with the first or the last piece.
    [Fact]
    public void AnchorPartsOfARunsStartAndEnd_StayOnItsFirstAndLastLine() {
        var anchors = new List<PdfLayoutAnchorRectangle>();
        var options = new PdfCreateOptions { PageOverlay = context => { anchors.AddRange(context.Anchors); return null; } };
        options.PageWidth = OfficeLength.Points(options.PageSetup.Margins.Left.ToPoints() + options.PageSetup.Margins.Right.ToPoints() + 100D);
        PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddRuns(new[] {
            new PdfTextRun(new string('w', 35), fontSize: OfficeLength.Points(12D), standardFont: PdfStandardFont.Courier).WithLayoutAnchor("r;c=1^,2,3!") })).ToBytes();

        Assert.Equal(new[] { "r;c=1^,2", "r;c=2", "r;c=2,3!" }, anchors.OrderBy(anchor => anchor.Top).Select(anchor => anchor.Anchor).Distinct());
    }

    // The space that leads a line belongs to it: once when it is thinner than the tolerance for touching the line, and only
    // from the top of the line's own page when it started on the one before. The page's text area runs from 72 to 192.
    [Theory]
    [InlineData(0D, 0.005D, 72D)]
    [InlineData(80D, 60D, 72D)]
    [InlineData(20D, 60D, 92D)]
    public void SpaceThatLeadsALine_CountsOnceAndOnItsOwnPage(double filler, double space, double expected) {
        var anchors = new List<PdfLayoutAnchorRectangle>();
        PdfDocument document = PdfDocument.Create(AnchorOptions(anchors));
        if (filler > 0D) document.Paragraph(paragraph => paragraph.AddText("FILLER"), style: new PdfParagraphStyle {
            LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(filler)), SpacingBefore = OfficeLength.Zero, SpacingAfter = OfficeLength.Zero });
        document.Spacer(space, leadsLine: true).Paragraph(paragraph => paragraph.AddRuns(new[] { PdfTextRun.Create("LINE").WithLayoutAnchor("a") }),
            style: new PdfParagraphStyle { SpacingBefore = OfficeLength.Zero, SpacingAfter = OfficeLength.Zero });

        Assert.True(Task.Run(() => document.ToBytes()).Wait(TimeSpan.FromMinutes(1)), "The layout does not end.");
        Assert.Equal(expected, Assert.Single(anchors).LineTop, 1);
    }

    // The other column, a placed frame or a table holds a line that starts where the space above a line starts or ends.
    [Theory]
    [InlineData("columns")]
    [InlineData("frame")]
    [InlineData("table")]
    public void SpaceThatLeadsALine_IsNotPartOfALineInAnotherFlow(string other) {
        var anchors = new List<PdfLayoutAnchorRectangle>();
        PdfDocument document = PdfDocument.Create(AnchorOptions(anchors));
        PdfParagraphStyle Exact(double height) => new() {
            LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(height)), SpacingBefore = OfficeLength.Zero, SpacingAfter = OfficeLength.Zero };
        RichParagraphBlock Line(string name, double height = 20D, PdfCanvasBlock? canvas = null) {
            PdfParagraphStyle style = Exact(height);
            style.AnchoredCanvas = canvas;
            return new RichParagraphBlock(new[] { PdfTextRun.Create(name).WithLayoutAnchor(name) }, OfficeAlignment.Left, null, style);
        }
        if (other == "columns") {
            document.Columns(content => {
                content.Paragraph(p => p.AddText("FILLER"), style: Exact(60D));
                content.Paragraph(p => p.AddRuns(Line("OTHER").Runs), style: Exact(20D)).ColumnBreak();
                content.Spacer(OfficeLength.Points(20D));
                document.Spacer(40D, leadsLine: true);
                content.Paragraph(p => p.AddRuns(Line("LINE").Runs), style: Exact(20D));
            }, new PdfMultiColumnOptions { ColumnCount = 2, BalanceLastPage = false });
        } else if (other == "frame") {
            var frame = new PdfPageCanvas().PlacedFlow(new IPdfBlock[] { Line("OTHER") }, 150D, 132D, 60D, 40D, 150D, 132D, 60D, 40D);
            document.Paragraph(p => p.AddText("FILLER"), style: Exact(20D)).Spacer(40D, leadsLine: true)
                .Paragraph(p => p.AddRuns(Line("LINE").Runs), style: Line("LINE", canvas: new PdfCanvasBlock(frame.Items)).Style);
        } else {
            document.Paragraph(p => p.AddText("FILLER"), style: Exact(20D)).Spacer(40D, leadsLine: true)
                .Table(new[] { new[] { PdfTableCell.RichTextCell(Line("OTHER").Runs) } }, style: new PdfTableStyle { HeaderRowCount = 0,
                    CellPaddingTop = OfficeLength.Zero, SpacingBefore = OfficeLength.Zero, LineHeight = 1D });
        }

        document.ToBytes();
        Assert.Equal(132D, Assert.Single(anchors, anchor => anchor.Anchor == "OTHER").LineTop, 1);
        if (other != "table") Assert.Equal(92D, Assert.Single(anchors, anchor => anchor.Anchor == "LINE").LineTop, 1);
    }

    // The text area ends at 192 points. The panel's line ends at 172 with 60 points of space after it, of which the
    // page holds 20 unless the space may reach past the text area.
    [Theory]
    [InlineData(true, 192D)]
    [InlineData(false, 232D)]
    public void SpaceAfterAPanelsLine_CountsOnlyTheSpaceThatThePageHolds(bool clip, double expected) {
        var anchors = new List<PdfLayoutAnchorRectangle>();
        PdfParagraphStyle Exact(double height) => new() {
            LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(height)), SpacingBefore = OfficeLength.Zero, SpacingAfter = OfficeLength.Zero };
        PdfDocument.Create(AnchorOptions(anchors)).Paragraph(p => p.AddText("FILLER"), style: Exact(80D))
            .Panel(panel => panel.Paragraph(p => p.AddRuns(new[] { PdfTextRun.Create("LINE").WithLayoutAnchor("a") }), style: Exact(20D)),
                new PdfPanelStyle { Padding = new OfficeInsets(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Zero),
                    SpacingBefore = OfficeLength.Zero, SpacingAfter = OfficeLength.Points(60D), ClipSpacingAfterAtFrameEnd = clip })
            .ToBytes();
        Assert.Equal(expected, Assert.Single(anchors).LineBottom, 1);
    }

    private static PdfCreateOptions AnchorOptions(List<PdfLayoutAnchorRectangle> anchors) => new() {
        PageSetup = { Size = new OfficePageSize(OfficeLength.Points(300D), OfficeLength.Points(264D)), Margins = { Left = OfficeLength.Points(72D), Right = OfficeLength.Points(72D), Top = OfficeLength.Points(72D), Bottom = OfficeLength.Points(72D) } },
        PageOverlay = context => { anchors.AddRange(context.Anchors); return null; }
    };

    private static long PeakRetainedPageContent(PdfCreateOptions options, string? expectedText = null) {
        using var output = new MemoryStream();
        PdfSaveResult result = PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddText("Body text")).SaveWithEvidence(output);
        if (expectedText != null) {
            Assert.Contains(expectedText, PdfTextExtractor.ExtractAllText(output.ToArray()), StringComparison.Ordinal);
        }
        return Assert.IsType<PdfSerializationReport>(result.Serialization).PeakRetainedPageContentBytes;
    }
}
