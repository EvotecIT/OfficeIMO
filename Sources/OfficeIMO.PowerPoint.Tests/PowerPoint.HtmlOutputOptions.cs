using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointHtmlOutputOptionsTests {
    [Fact]
    public void ChartValuesFollowTheCultureInHtmlAndPdfAndImportUnchanged() {
        var german = System.Globalization.CultureInfo.GetCultureInfo("de-DE");
        using var presentation = PowerPointDocument.Create();
        presentation.AddSlide().AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Rate", new[] { 0.35, 0.85 }) }),
            new PowerPointChartOptions { Left = OfficeLength.Points(40), Top = OfficeLength.Points(40), Width = OfficeLength.Points(500), Height = OfficeLength.Points(300) })
            .DataLabels(true);

        string html = presentation.ToHtml(new PowerPointHtmlExportOptions { Culture = german });
        Assert.Contains(">0,35</td>", html, StringComparison.Ordinal);
        Assert.Contains(">0.35</td>", presentation.ToHtml(), StringComparison.Ordinal);
        using PowerPointDocument restored = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToPowerPoint();
        Assert.True(restored.Slides[0].Charts.Single().TryGetSnapshot(out PowerPointChartSnapshot chart));
        Assert.Equal(new[] { 0.35, 0.85 }, chart.Data.Series[0].Values);

        string Pdf(System.Globalization.CultureInfo? culture) => OfficeIMO.Pdf.PdfReadDocument.Open(OfficeIMO.PowerPoint.Pdf.PowerPointPdfConverterExtensions
            .ToPdf(presentation, new OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions { Culture = culture }).ToBytes()).ExtractText();
        Assert.Contains("0,35", Pdf(german), StringComparison.Ordinal);
        Assert.Contains("0.35", Pdf(null), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(PowerPointHtmlExportProfile.SemanticSlides, "PowerPoint Presentation")]
    [InlineData(PowerPointHtmlExportProfile.VisualReview, "PowerPoint Visual Review")]
    public void HeadingIsWrittenByDefaultAndCanBeOmitted(PowerPointHtmlExportProfile profile, string fallback) {
        using var presentation = CreateWithOffSlideShape();
        var options = new PowerPointHtmlExportOptions { ExportProfile = profile };

        string withHeading = presentation.ToHtml(options);
        options.Heading = OfficeHeadingMode.Omit;
        string withoutHeading = presentation.ToHtml(options);

        Assert.Contains("<h1>" + fallback + "</h1>", withHeading, StringComparison.Ordinal);
        Assert.DoesNotContain("<h1>", withoutHeading, StringComparison.Ordinal);
        // The heading is the only difference; the document title is still set.
        Assert.Contains("<title>" + fallback + "</title>", withoutHeading, StringComparison.Ordinal);
        Assert.Equal(withHeading.Replace("<h1>" + fallback + "</h1>", string.Empty), withoutHeading);
    }

    [Theory]
    [InlineData(PowerPointHtmlExportProfile.SemanticSlides)]
    [InlineData(PowerPointHtmlExportProfile.VisualReview)]
    public void SlideHeadingsAreWrittenByDefaultAndCanBeOmitted(PowerPointHtmlExportProfile profile) {
        using var presentation = CreateWithOffSlideShape();
        var options = new PowerPointHtmlExportOptions { ExportProfile = profile };

        string withHeadings = presentation.ToHtml(options);
        options.SlideHeadings = OfficeHeadingMode.Omit;
        string withoutHeadings = presentation.ToHtml(options);

        Assert.Contains("<h2>Slide 1</h2>", withHeadings, StringComparison.Ordinal);
        Assert.Equal(withHeadings.Replace("<h2>Slide 1</h2>", string.Empty), withoutHeadings);
    }

    [Fact]
    public void OmittedHeadingIgnoresTitle() {
        using var presentation = CreateWithOffSlideShape();
        var options = new PowerPointHtmlExportOptions { DocumentOutput = { Title = "Quarterly review" }, Heading = OfficeHeadingMode.Omit };

        string html = presentation.ToHtml(options);

        Assert.DoesNotContain("<h1>", html, StringComparison.Ordinal);
        Assert.Contains("<title>Quarterly review</title>", html, StringComparison.Ordinal);
    }

    [Fact]
    public void RenderDiagnosticsAreVisibleByDefaultAndCanBeLeftOutWhileStillReported() {
        using var presentation = CreateWithOffSlideShape();
        PowerPointHtmlExportOptions options = new PowerPointHtmlExportOptions { ExportProfile = PowerPointHtmlExportProfile.VisualReview, Style = OfficeHtmlStyle.Report };

        string visible = presentation.ToHtml(options, out OfficeConversionReport visibleReport);
        options.IncludeRenderDiagnostics = false;
        string omitted = presentation.ToHtml(options, out OfficeConversionReport omittedReport);

        Assert.Contains("<ul class=\"officeimo-snapshot-diagnostics\">", visible, StringComparison.Ordinal);
        Assert.Contains("data-officeimo-diagnostic-code=\"invalid-shape-bounds\"", visible, StringComparison.Ordinal);
        Assert.DoesNotContain("officeimo-snapshot-diagnostics\"", omitted, StringComparison.Ordinal);
        Assert.DoesNotContain("invalid-shape-bounds", omitted, StringComparison.Ordinal);
        Assert.Contains(omittedReport.Diagnostics, _ => _.Code == "invalid-shape-bounds");
        Assert.Equal(visibleReport.Diagnostics.Select(_ => _.Code), omittedReport.Diagnostics.Select(_ => _.Code));
    }

    [Fact]
    public void CloneCopiesHeadingAndRenderDiagnosticChoices() {
        var options = new PowerPointHtmlExportOptions { Heading = OfficeHeadingMode.Omit, SlideHeadings = OfficeHeadingMode.Omit, IncludeRenderDiagnostics = false };

        PowerPointHtmlExportOptions clone = options.Clone();

        Assert.Equal(OfficeHeadingMode.Omit, clone.Heading);
        Assert.Equal(OfficeHeadingMode.Omit, clone.SlideHeadings);
        Assert.False(clone.IncludeRenderDiagnostics);
    }

    [Fact]
    public void VisualReviewSnapshotEmbedsSuppliedFonts() {
        using var presentation = CreateWithCalibriText();
        PowerPointHtmlExportOptions options = new PowerPointHtmlExportOptions { ExportProfile = PowerPointHtmlExportProfile.VisualReview, Style = OfficeHtmlStyle.Report };
        string installed = presentation.ToHtml(options);
        var fonts = new OfficeFontFaceCollection().Add("Calibri", ReadBaselineSans());
        options.Fonts = fonts;

        string supplied = presentation.ToHtml(options);

        Assert.Contains(SlideSvg(presentation, new PowerPointImageExportOptions { Fonts = fonts }), supplied, StringComparison.Ordinal);
        Assert.Equal(supplied, presentation.ToHtml(options.Clone()));
        Assert.NotEqual(installed, supplied);
    }

    [Fact]
    public void VisualReviewSnapshotEmbedsOnlyTheFacesItsTextUses() {
        using var presentation = CreateWithCalibriText();
        var fonts = new OfficeFontFaceCollection()
            .Add("Calibri", ReadBaselineSans())
            .Add("Calibri", ReadBaselineSans("Bold"), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold))
            .Add("Calibri", ReadBaselineSans("Italic"), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Italic))
            .Add("Calibri", ReadBaselineSans("BoldItalic"), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold | OfficeFontStyle.Italic));
        var options = new PowerPointHtmlExportOptions { ExportProfile = PowerPointHtmlExportProfile.VisualReview, Fonts = fonts };

        string regular = presentation.ToHtml(options);
        presentation.Slides[0].TextBoxes.Single().Bold = true;
        string bold = presentation.ToHtml(options);

        Assert.Equal(new[] { "font-weight:400;font-stretch:100%;font-style:normal" }, EmbeddedFaces(regular));
        Assert.Equal(new[] { "font-weight:700;font-stretch:100%;font-style:normal" }, EmbeddedFaces(bold));
    }

    [Fact]
    public void VisualReviewSnapshotKeepsPlatformFontsWithoutFonts() {
        using var presentation = CreateWithCalibriText();
        PowerPointHtmlExportOptions options = new PowerPointHtmlExportOptions { ExportProfile = PowerPointHtmlExportProfile.VisualReview, Style = OfficeHtmlStyle.Report };

        string html = presentation.ToHtml(options);

        Assert.Null(options.Fonts);
        Assert.Null(options.Clone().Fonts);
        Assert.Contains(SlideSvg(presentation, new PowerPointImageExportOptions()), html, StringComparison.Ordinal);
    }

    static string SlideSvg(PowerPointDocument presentation, PowerPointImageExportOptions options) =>
        OfficeDrawingSvgExporter.ToSvg(presentation.Slides[0].CreateVisualSnapshot(options).Drawing, resourceIdPrefix: "slide-1-");

    static byte[] ReadBaselineSans(string face = "Regular") =>
        File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Fonts", "OfficeIMOBaselineSans-" + face + ".ttf"));

    // The weight, stretch and style of each embedded face.
    static IEnumerable<string> EmbeddedFaces(string html) =>
        System.Text.RegularExpressions.Regex.Matches(html, "@font-face\\{[^}]*\\) format\\(\"truetype\"\\);([^}]*);\\}")
            .Cast<System.Text.RegularExpressions.Match>()
            .Select(_ => _.Groups[1].Value);

    static PowerPointDocument CreateWithCalibriText() {
        var presentation = PowerPointDocument.Create();
        presentation.SlideSize.Size(OfficeLength.Points(320), OfficeLength.Points(120));
        var box = presentation.AddSlide().AddTextBox("Pinned fonts", OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(280), OfficeLength.Points(60));
        box.FontFamily = "Calibri";
        return presentation;
    }

    static PowerPointDocument CreateWithOffSlideShape() {
        var presentation = PowerPointDocument.Create();
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(160),OfficeIMO.OfficeLength.Points(100));
        presentation.AddSlide().AddRectangle(OfficeIMO.OfficeLength.Points(500), OfficeIMO.OfficeLength.Points(500), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), "Outside slide bounds");
        return presentation;
    }
}
