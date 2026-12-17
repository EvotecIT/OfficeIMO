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

    private static long PeakRetainedPageContent(PdfCreateOptions options, string? expectedText = null) {
        using var output = new MemoryStream();
        PdfSaveResult result = PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddText("Body text")).SaveWithEvidence(output);
        if (expectedText != null) {
            Assert.Contains(expectedText, PdfTextExtractor.ExtractAllText(output.ToArray()), StringComparison.Ordinal);
        }
        return Assert.IsType<PdfSerializationReport>(result.Serialization).PeakRetainedPageContentBytes;
    }
}
