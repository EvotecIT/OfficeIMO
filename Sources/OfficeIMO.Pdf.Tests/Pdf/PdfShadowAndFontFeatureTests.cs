using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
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
