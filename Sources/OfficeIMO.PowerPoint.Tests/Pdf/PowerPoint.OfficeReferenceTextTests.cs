using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using UglyToad.PdfPig.Content;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>Compares slide text and charts with PDFs that PowerPoint exported from the same presentations.</summary>
public sealed class PowerPointOfficeReferenceTextTests {
    private static string Sources => Path.Combine(RepositoryTestPaths.Find(), "Sources");
    private static string DenseLayout => Path.Combine(Sources, "OfficeIMO.Pdf.Tests", "Pdf", "ReferenceBaselines", "native-powerpoint-dense-layout.pptx");
    private static string DenseLayoutReference => Path.Combine(Path.GetDirectoryName(DenseLayout)!, "microsoft-powerpoint-16.109-native-powerpoint-dense-layout.pdf");
    private static string ThemeDeck => Path.Combine(Sources, "OfficeIMO.TestAssets", "Documents", "PowerPointNativeThemeTint", "p1-tables-charts.pptx");
    private static string ThemeDeckReference => Path.Combine(Path.GetDirectoryName(ThemeDeck)!, "microsoft-powerpoint-16.113.4-tables-charts.pdf");

    [Fact]
    public void HangingBulletsAndPercentageLeadingFollowThePowerPointExport() {
        using var expected = UglyToad.PdfPig.PdfDocument.Open(DenseLayoutReference);
        using var actual = UglyToad.PdfPig.PdfDocument.Open(Export(DenseLayout));

        foreach (string text in new[] { "•", "Explicit", "Tight" })
            Assert.InRange(Left(actual, 1, text) - Left(expected, 1, text), -0.5D, 0.5D);
        double Step(UglyToad.PdfPig.PdfDocument pdf) => Baseline(pdf, 1, "Explicit") - Baseline(pdf, 1, "Tight");
        Assert.InRange(Step(actual) - Step(expected), -0.25D, 0.25D);
    }

    [Fact]
    public void TitleUsesItsMasterPlaceholderAnchorAndSpacing() {
        using var expected = UglyToad.PdfPig.PdfDocument.Open(ThemeDeckReference);
        using var actual = UglyToad.PdfPig.PdfDocument.Open(Export(ThemeDeck));

        Assert.InRange(Baseline(actual, 4, "slide") - Baseline(expected, 4, "slide"), -5D, 5D);
    }

    [Fact]
    public void ColumnChartUsesItsStoredTextSizesAndDrawsTheTopGridline() {
        using PowerPointDocument presentation = PowerPointDocument.Load(ThemeDeck);
        PowerPointChart chart = presentation.Slides[2].Charts.Single();
        Assert.True(chart.TryGetSnapshot(out PowerPointChartSnapshot snapshot, out string? reason), reason);
        OfficeChartSnapshot office = PowerPointChartSnapshotMapper.ToOfficeSnapshot(snapshot, snapshot.Width.ToPoints(), snapshot.Height.ToPoints());
        Assert.Equal(11.97D, office.Layout.AxisLabelFontSize.ToPoints(), 6);
        Assert.Equal(11.97D, office.Layout.LegendFontSize.ToPoints(), 6);

        // The PowerPoint page rules the value axis at 0 through 6.
        using var actual = UglyToad.PdfPig.PdfDocument.Open(Export(ThemeDeck));
        double six = Baseline(actual, 3, "6"), five = Baseline(actual, 3, "5");
        double plotWidth = chart.Width.ToPoints() * 0.75D;
        double[] rules = actual.GetPage(3).Paths.Select(path => path.GetBoundingRectangle()).Where(bounds => bounds.HasValue)
            .Select(bounds => bounds!.Value).Where(bounds => bounds.Width > plotWidth && bounds.Height < 2D)
            .Select(bounds => bounds.Bottom).ToArray();
        Assert.Contains(rules, rule => Math.Abs(rule - six) < (six - five) / 2D);
    }

    [Fact]
    public void BodyPlaceholderInheritsItsListFormattingFromTheMaster() {
        using PowerPointDocument presentation = PowerPointDocument.Load(ThemeDeck);
        const int page = 5;
        // The empty title follows the layout's content placeholder instead, which stores no list formatting of its own.
        PowerPointTextBox body = presentation.Slides[page - 1].GetPlaceholder(PowerPointPlaceholderType.Title)!;
        body.PlaceholderIndex = 1;
        body.PlaceholderType = null;
        body.Text = "Parent";
        body.AddParagraph("Child").Level = 1;
        body.AddParagraph(string.Empty);

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(presentation.ToPdf().ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        const double frame = 66D + 7.2D;
        // The master gives level one marL 228600, level two marL 685800, both with indent -228600.
        Assert.InRange(Left(pdf, page, "Parent") - frame, 17D, 21D);
        Assert.InRange(Left(pdf, page, "Child") - frame, 53D, 57D);
        Letter[] bullets = pdf.GetPage(page).Letters.Where(letter => letter.Value == "•").ToArray();
        Assert.Equal(2, bullets.Length);
        Assert.InRange(bullets[0].StartBaseLine.X - frame, -1D, 1D);
        Assert.InRange(bullets[1].StartBaseLine.X - frame, 35D, 37D);
    }

    private static byte[] Export(string path) {
        using PowerPointDocument presentation = PowerPointDocument.Load(path);
        return presentation.ToPdf().ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
    }

    private static Letter First(UglyToad.PdfPig.PdfDocument pdf, int page, string text) =>
        pdf.GetPage(page).GetWords().First(word => word.Text == text).Letters[0];

    private static double Left(UglyToad.PdfPig.PdfDocument pdf, int page, string text) => First(pdf, page, text).StartBaseLine.X;

    private static double Baseline(UglyToad.PdfPig.PdfDocument pdf, int page, string text) => First(pdf, page, text).StartBaseLine.Y;
}
