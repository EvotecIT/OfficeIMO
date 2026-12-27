using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfShadowAndFontFeatureTests {
    [Fact]
    public void EqualShadowsAreDecorationThatSharesOneImage() {
        var shadow = new OfficeShadow(OfficeColor.Black, 0.4, 2, 3, 6) { SpreadRadius = 2 };
        using PdfDocument document = PdfDocument.Create(new PdfCreateOptions { TaggedStructureMode = PdfTaggedStructureMode.CatalogMarkers });
        for (int i = 0; i < 3; i++)
            document.Content.Panel(panel => panel.Paragraph(p => p.AddText("Card")),
                new PdfPanelStyle { Background = OfficeColor.White, SpacingAfter = OfficeLength.Points(24), Shadow = shadow });

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes());
        var page = pdf.GetPage(1);
        var images = page.GetImages().ToArray();

        Assert.Equal(3, images.Length);
        Assert.Single(Encoding.GetEncoding("ISO-8859-1").GetString(document.ToBytes()).Split(new[] { "/SMask " }, StringSplitOptions.None).Skip(1));
        Assert.All(images, image => Assert.True(image.BoundingBox.Width > page.Width - 144D));
        Assert.Equal(3, page.GetMarkedContents().Count(content => content.IsArtifact && content.Images.Count == 1));
        Assert.Equal(3, page.GetWords().Count(word => word.Text == "Card"));
    }

    [Fact]
    public void ATableCastsOneShadowThatPageBreaksCutWithoutMovingTheLayout() {
        byte[] Create(OfficeShadow? shadow) {
            using PdfDocument document = PdfDocument.Create();
            document.Content.Table(Enumerable.Range(0, 100).Select(i => new[] { "Row", "value" }),
                new PdfTableOptions { Style = new PdfTableStyle { HeaderRowCount = 1, RepeatHeaderRowCount = 1, Shadow = shadow } });
            return document.ToBytes();
        }

        using var plain = UglyToad.PdfPig.PdfDocument.Open(Create(null));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(Create(new OfficeShadow(OfficeColor.Red, 1, 5, 5)), new UglyToad.PdfPig.ParsingOptions { ClipPaths = true });

        var above = new List<double>();
        var below = new List<double>();
        Assert.Equal(3, pdf.NumberOfPages);
        for (int number = 1; number <= 3; number++) {
            var page = pdf.GetPage(number);
            Assert.Equal(plain.GetPage(number).GetWords().Select(word => (word.Text, word.BoundingBox)), page.GetWords().Select(word => (word.Text, word.BoundingBox)));
            var shadow = Assert.Single(page.Paths, path => path.IsFilled && path.FillColor!.ToRGBValues() is (1d, 0d, 0d)).GetBoundingRectangle()!.Value;
            above.Add(shadow.Top - page.GetWords().Max(word => word.BoundingBox.Top));
            below.Add(page.GetWords().Min(word => word.BoundingBox.Bottom) - shadow.Bottom);
        }
        // The shadow is 5 points lower than the table. Only the first page has its upper edge and only the last one its lower edge.
        Assert.Equal(new[] { 0D, 5D, 5D }, above.Select(value => Math.Round(value - above[0], 2)));
        Assert.Equal(new[] { 0D, 0D, 5D }, below.Select(value => Math.Round(value - below[0], 2)));
    }

    [Fact]
    public void TablesBelowEachOtherCastSeparateShadowsInAThemeColor() {
        using PdfDocument document = PdfDocument.Create();
        var options = new PdfTableOptions { Style = new PdfTableStyle { Shadow = new OfficeShadow(OfficeColor.Accent1, 1, 5, 5) } };
        document.Content.Table(new[] { new[] { "First" } }, options);
        document.Content.Table(new[] { new[] { "Second" } }, options);

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes());
        var words = pdf.GetPage(1).GetWords().ToArray();
        OfficeColor color = PdfThemeColors.Literal(OfficeColor.Accent1);
        double[] shadows = pdf.GetPage(1).Paths.Where(path => path.IsFilled && path.FillColor!.ToRGBValues() is var (red, _, blue) &&
            Math.Round(red * 255D) == color.R && Math.Round(blue * 255D) == color.B).Select(path => path.GetBoundingRectangle()!.Value.Height).ToArray();

        Assert.Equal(2, shadows.Length);
        Assert.All(shadows, height => Assert.True(height < 1.5D * (words[0].BoundingBox.Bottom - words[1].BoundingBox.Bottom)));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ATableInAHeaderOrAPlacedFrameKeepsItsShadow(bool header) {
        using PdfDocument document = PdfDocument.Create();
        var options = new PdfTableOptions { Style = new PdfTableStyle { Shadow = new OfficeShadow(OfficeColor.Red, 1, 5, 5) } };
        if (header) {
            document.Header(builder => builder.Content(content => content.Table(new[] { new[] { "Cell" } }, options), OfficeLength.Points(20)));
        } else {
            using PdfDocument story = PdfDocument.Create();
            story.Content.Table(new[] { new[] { "Cell" } }, options);
            document.Content.Canvas(page => page.PlacedFlow(story.Blocks.ToList(), 100, 300, 200, 100, 100, 300, 200, 100));
        }
        document.Content.Table(new[] { new[] { "Body" } }, options);

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes());
        var shadows = pdf.GetPage(1).Paths.Where(path => path.IsFilled && path.FillColor!.ToRGBValues() is (1d, 0d, 0d)).Select(path => path.GetBoundingRectangle()!.Value).ToArray();
        Assert.Equal(2, shadows.Length);
        // Each table has its own shadow at its own place.
        Assert.All(pdf.GetPage(1).GetWords(), word => Assert.Single(shadows, shadow => shadow.Bottom < word.BoundingBox.Bottom && shadow.Top > word.BoundingBox.Bottom));
    }

    [Fact]
    public void TheShadowOfAPictureHasTheShapeThatItsClipAndRotationLeave() {
        using PdfDocument document = PdfDocument.Create();
        byte[] picture = OfficeJpegCodec.Encode(new OfficeRasterImage(8, 8, OfficeColor.Blue));
        document.Content.Image(picture, OfficeLength.Points(100), OfficeLength.Points(100), new PdfImageStyle {
            Rotation = 45, ClipPath = OfficeClipPath.Rectangle(100, 100), Shadow = new OfficeShadow(OfficeColor.Red, 1, 0, 0)
        });

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes());
        var shadow = Assert.Single(pdf.GetPage(1).Paths, path => path.IsFilled && path.FillColor!.ToRGBValues() is (1d, 0d, 0d));

        // A square turned by 45 degrees in a square of the same size is an octagon.
        Assert.Equal(8, shadow.SelectMany(part => part.Commands).OfType<UglyToad.PdfPig.Core.PdfSubpath.Line>()
            .SelectMany(line => new[] { line.From, line.To }).Select(point => (Math.Round(point.X, 1), Math.Round(point.Y, 1))).Distinct().Count());
    }

    [Fact]
    public void ANegativeSpreadShrinksTheShadowOfAPictureInARectangle() {
        using PdfDocument document = PdfDocument.Create();
        byte[] picture = OfficeJpegCodec.Encode(new OfficeRasterImage(16, 8, OfficeColor.Blue));
        document.Content.Image(picture, OfficeLength.Points(100), OfficeLength.Points(100), new PdfImageStyle {
            Fit = OfficeImageFit.Contain, ClipPath = OfficeClipPath.Rectangle(100, 100), Shadow = new OfficeShadow(OfficeColor.Red, 1, 0, 30) { SpreadRadius = -10 }
        });

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes());
        var shadow = Assert.Single(pdf.GetPage(1).Paths, path => path.IsFilled && path.FillColor!.ToRGBValues() is (1d, 0d, 0d)).GetBoundingRectangle()!.Value;
        var image = Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox;
        Assert.Equal((80D, 30D), (Math.Round(shadow.Width, 1), Math.Round(shadow.Height, 1)));
        Assert.Equal((10D, 40D), (Math.Round(shadow.Left - image.Left, 1), Math.Round(image.Top - shadow.Top, 1)));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ATableCellViewportCutsTheShadowOfItsPicture(bool canvas) {
        using PdfDocument document = PdfDocument.Create();
        var picture = new PdfTableCellImage(OfficeJpegCodec.Encode(new OfficeRasterImage(8, 8, OfficeColor.Blue)), OfficeLength.Points(80), OfficeLength.Points(80),
            new PdfImageStyle { Shadow = new OfficeShadow(OfficeColor.Red, 1, 5, 5) });
        PdfTableCell cell = PdfTableCell.WithImages(string.Empty, new[] { picture }).WithViewport(new PdfTableCellViewport(
            OfficeLength.Points(200), OfficeLength.Points(200), OfficeLength.Points(60), OfficeLength.Points(60)));
        var style = new PdfTableStyle { ColumnWidths = new List<OfficeLength?> { OfficeLength.Points(60) } };
        if (canvas) document.Content.Canvas(page => page.Table(new[] { new[] { cell } }, OfficeLength.Points(100), OfficeLength.Points(100), OfficeLength.Points(60), OfficeLength.Points(60), style: style));
        else document.Content.Table(new[] { new[] { cell } }, new PdfTableOptions { Style = style });

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes(), new UglyToad.PdfPig.ParsingOptions { ClipPaths = true });
        var shadow = Assert.Single(pdf.GetPage(1).Paths, path => path.IsFilled && path.FillColor!.ToRGBValues() is (1d, 0d, 0d)).GetBoundingRectangle()!.Value;
        Assert.InRange(shadow.Width, 1D, 60.1D);
        Assert.InRange(shadow.Height, 1D, 60.1D);
    }

    [Fact]
    public void AMissingFeatureNamesTheFontsThatDrawTheText() {
        byte[] regular = File.ReadAllBytes(PdfComplianceTestFonts.FindBundledOpenTypeCffFont()!);
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions().ReportDiagnosticsTo(report);
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Text", regular, bold: File.ReadAllBytes(PdfComplianceTestFonts.FindBundledTrueTypeFont()!)));
        options.RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(new[] {
            new PdfEmbeddedFontFallbackCandidate("Ideograph", ManagedTextShapingTestAssets.CreateSpacedFont(1000, 32, 0x4E2D))
        }));
        using PdfDocument document = PdfDocument.Create(options);
        // The run takes its bold face from the header row, and no face of its family has the ideograph.
        var run = new PdfTextRun("Text \u4E2D", fontFamily: "Text").WithFeatureSettings(OfficeTextFeatureSettings.Default.With("zzzz", 1));
        document.Content.Table(new[] { new[] { PdfTableCell.RichTextCell(new[] { run }) } }, new PdfTableOptions { Style = new PdfTableStyle { HeaderRowCount = 1 } });

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes());
        string[] drawn = pdf.GetPage(1).Letters.Select(letter => letter.FontName!.Split('+').Last()).Distinct().ToArray();
        Assert.Equal(new[] { "Text-Bold", "Ideograph-Bold" }, drawn);
        Assert.Equal(drawn, report.Warnings.Where(warning => warning.Code == "missing-font-feature").Select(warning => warning.Details["font"]));
    }

    [Fact]
    public void NumberFeaturesApplyToDigitsAndAMissingFeatureIsReported() {
        byte[] font = File.ReadAllBytes(PdfComplianceTestFonts.FindBundledOpenTypeCffFont()!);
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions().ReportDiagnosticsTo(report);
        options.RegisterFontFamily(PdfStandardFont.Helvetica, new PdfEmbeddedFontFamily("Digits", font));
        using PdfDocument document = PdfDocument.Create(options);
        void Add(string? feature) => document.Content.Paragraph(p => {
            var run = p.AddText("1171");
            if (feature != null) run.FeatureSettings(OfficeTextFeatureSettings.Default.With(feature, 1));
        });
        Add(null);
        Add("pnum");
        Add("zzzz");

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToBytes());
        double[] widths = pdf.GetPage(1).GetWords().Where(word => word.Text == "1171").Select(word => word.BoundingBox.Width).ToArray();

        Assert.Equal(3, widths.Length);
        Assert.True(widths[1] < widths[0] - 1D);
        Assert.Equal(widths[0], widths[2], 3);
        Assert.Contains("'zzzz'", Assert.Single(report.Warnings, warning => warning.Code == "missing-font-feature").Message, StringComparison.Ordinal);
    }
}
