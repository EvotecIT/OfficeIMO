using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.TestAssets;
using System.Text;
using PdfCore = OfficeIMO.Pdf;
using Xunit;
using OfficeIMO.TestSupport;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Fact]
    public void HtmlPdf_AuthoredExplicitFamilyWinsOverNamedFallbackForCoveredMultilingualText() {
        byte[] regular = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fonts", "Carlito-Regular.ttf"));
        byte[] bold = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fonts", "Carlito-Bold.ttf"));
        var options = new HtmlPdfExportOptions {
            SystemFontFallback = false,
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        }.WithEmbeddedFontFamily(new PdfCore.PdfEmbeddedFontFamily("Carlito", regular, bold));
        options.PdfOptions.RegisterNamedFontFamily(new PdfCore.PdfEmbeddedFontFamily("Arial", regular, bold));
        const string heading = "Ελληνικά";
        const string body = "Zażółć gęślą jaźń · Русский · Čeština";
        HtmlConversionDocument source = HtmlConversionDocument.Parse(
            "<style>body{font:10pt 'Carlito',sans-serif}</style><h1>" + heading + "</h1><p>" + body + "</p>");

        using PdfCore.PdfDocument pdf = source.ToPdf(options);
        PdfCore.PdfReadDocument read = PdfCore.PdfReadDocument.Open(pdf.ToBytes());
        PdfCore.PdfFontInventory inventory = PdfCore.PdfFontInspector.Inspect(read);

        Assert.Equal(new[] { "Carlito-Bold", "Carlito-Regular" },
            inventory.Fonts.Where(font => font.IsEmbedded).Select(font => font.FamilyName)
                .Distinct().OrderBy(name => name, StringComparer.Ordinal));
        string extracted = read.ExtractText();
        Assert.Contains(heading, extracted, StringComparison.Ordinal);
        Assert.Contains(body, extracted, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("", 0)]
    [InlineData(":first", 0)]
    [InlineData(":right", 0)]
    [InlineData(":left", 1)]
    [InlineData(" Report", 0)]
    public void HtmlPdf_LibraryDefaultMeasuresUnicodePageTextBeforeRetainingWrappedLines(string selector, int pageIndex) {
        string? installedFamily = PdfCore.PdfCreateOptions.DefaultDocumentFontFamilyFallback.Split(',')
            .Select(candidate => candidate.Trim())
            .FirstOrDefault(candidate => PdfCore.PdfEmbeddedFontFamily.TryFromSystem(candidate, out _));
        // This is a system-font integration contract; portable registered-font
        // metrics are covered independently by the natural-line tests.
        if (installedFamily == null) return;
        var family = PdfCore.PdfEmbeddedFontFamily.FromSystem(installedFamily);
        const string header = "łłłłłłłłłłłł";
        string html = "<style>@page{size:100px 200px;margin:60px 0 0}@page" + selector + "{"
            + "@top-center{font:16px Arial;content:'" + header + "'}}"
            + "body{margin:0;font:16px Arial}</style><div style='"
            + (selector == " Report" ? "page:Report" : "") + "'>ASCII body</div>"
            + (pageIndex == 1 ? "<div style='break-before:page'>Second page</div>" : "");
        HtmlConversionDocument document = HtmlConversionDocument.Parse(html);
        HtmlPdfRenderResult automatic = HtmlPdfRenderedConverter.Convert(document, new HtmlPdfExportOptions());
        HtmlPdfRenderResult explicitFont = HtmlPdfRenderedConverter.Convert(document,
            new HtmlPdfExportOptions { }.WithEmbeddedFontFamily(family));
        HtmlRenderText MarginText(HtmlPdfRenderResult result) => Assert.Single(
            result.RenderResult!.Document.Pages[pageIndex].Visuals.OfType<HtmlRenderText>(),
            text => text.SemanticRole == "page-margin");

        Assert.Equal(MarginText(explicitFont).Height, MarginText(automatic).Height, 6);
        Assert.Equal(MarginText(explicitFont).Y, MarginText(automatic).Y, 6);
        Assert.Equal(header, MarginText(automatic).Text);
    }

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(true, false, false)]
    [InlineData(true, true, false)]
    [InlineData(false, false, true)]
    [InlineData(true, true, true)]
    public void HtmlPdf_ShortLineUsesTheCallerNamedFaceAndKeepsHighAscentVisible(
        bool precedingNormalText, bool largeParagraphFont, bool inlineImage) {
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithVerticalMetrics('A', 1069, -200, 1040);
        var options = new HtmlPdfExportOptions { Margins = HtmlRenderMargins.All(0D) };
        options.ResourcePolicy.AllowDocumentFontEmbedding = true;
        options.PdfOptions.RegisterNamedFontFamily(new PdfCore.PdfEmbeddedFontFamily("Arial", font));

        string image = inlineImage ? "<img style='width:40px;height:40px' src='data:image/png;base64,"
            + Convert.ToBase64String(OfficeIMO.Tests.Pdf.PdfPngTestImages.CreateRgbPng(255, 0, 0)) + "'>" : string.Empty;
        HtmlConversionDocument source = HtmlConversionDocument.Parse("<div style='font:" + (largeParagraphFont ? "100" : "20") + "px/20px Arial'>"
                + (precedingNormalText ? (largeParagraphFont ? "<span style='text-shadow:0 0 red'>A</span>" : "A") : string.Empty)
                + "<span style='font-size:" + (largeParagraphFont ? "20px" : "100px;text-shadow:0 0 red") + "'>A</span>"
                + image + "</div>");
        HtmlPdfRenderResult result = HtmlPdfRenderedConverter.Convert(source, options);
        var scopedOptions = new HtmlPdfExportOptions(options);
        scopedOptions.Fonts.Add("Arial", font);
        HtmlPdfRenderResult scoped = HtmlPdfRenderedConverter.Convert(source, scopedOptions);
        HtmlRenderText text = Assert.Single(result.RenderResult!.Document.Pages[0].Visuals
            .OfType<HtmlRenderText>(), run => run.Font.Size == 100D);
        Assert.True(result.Document.Options.TryResolveNamedFontFace("Arial", false, false, out PdfCore.PdfNamedFontFace face));
        Assert.True(result.Document.Options.TryGetNamedFontProgram(face, out PdfCore.PdfTrueTypeFontProgram? program));
        double ascent = program!.GetAscender(100D);
        HtmlRenderText scopedText = Assert.Single(scoped.RenderResult!.Document.Pages[0].Visuals
            .OfType<HtmlRenderText>(), run => run.Font.Size == 100D);

        // Retaining the selected named program gives both routes the same used
        // CSS font box, including its ordinary-line quantization.
        Assert.Equal(scopedText.Y, text.Y, 6);
        Assert.Equal(ascent - 100D, text.PaintTopOverflow, 3);
        HtmlRenderSemanticGroup shadow = Assert.Single(
            EnumerateRenderVisuals(result.RenderResult.Document.Pages[0].Scene)
                .OfType<HtmlRenderSemanticGroup>(),
            group => group.Source?.Contains(":text-shadow", StringComparison.Ordinal) == true);
        HtmlRenderEffectGroup sample = Assert.IsType<HtmlRenderEffectGroup>(Assert.Single(shadow.Visuals));
        HtmlRenderText shadowText = Assert.IsType<HtmlRenderText>(Assert.Single(sample.Visuals));
        Assert.Equal(text.PaintTopOverflow, shadowText.PaintTopOverflow, 3);
        Assert.True(sample.Y <= shadowText.Y - shadowText.PaintTopOverflow);
        string extracted = PdfCore.PdfReadDocument.Open(result.Document.ToBytes()).ExtractText();
        Assert.Equal(precedingNormalText ? "AA" : "A", string.Concat(extracted.Where(c => !char.IsWhiteSpace(c))));
    }

    [Fact]
    public void HtmlPdf_ShortNamedFaceImageKeepsFollowingFlowBelowItsBaseline() {
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithVerticalMetrics('A', 1069, -200, 1040);
        var options = new HtmlPdfExportOptions { Margins = HtmlRenderMargins.All(0D) };
        options.ResourcePolicy.AllowDocumentFontEmbedding = true;
        options.PdfOptions.RegisterNamedFontFamily(new PdfCore.PdfEmbeddedFontFamily("Arial", font));
        options.PdfOptions.RegisterNamedFontFamily(new PdfCore.PdfEmbeddedFontFamily("Following",
            ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('N', 'E', 'X', 'T')));
        string image = Convert.ToBase64String(OfficeIMO.Tests.Pdf.PdfPngTestImages.CreateRgbPng(255, 0, 0));
        string html = "<div style='font:20px/20px Arial'><span style='font-size:100px'>A</span>"
            + "<img style='width:40px;height:40px' src='data:image/png;base64," + image + "'></div>"
            + "<div style='margin:0;font:10px/20px Following;background:blue'>NEXT</div>";

        HtmlPdfRenderResult result = HtmlPdfRenderedConverter.Convert(HtmlConversionDocument.Parse(html), options);

        IReadOnlyList<HtmlRenderVisual> visuals = result.RenderResult!.Document.Pages[0].Visuals;
        HtmlRenderImage renderedImage = Assert.Single(visuals.OfType<HtmlRenderImage>());
        HtmlRenderText following = Assert.Single(visuals.OfType<HtmlRenderText>(), text => text.Text == "NEXT");
        Assert.True(following.LayoutY >= renderedImage.Y + renderedImage.Height,
            "The selected-face image baseline must also advance the containing line's flow height.");
        Assert.Equal(40D, renderedImage.Height, 3);
        Assert.Contains("NEXT", PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.Document.ToBytes())).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlPdf_InstalledFontMeasurementKeepsPrintedFlexLinksTogether() {
        string? installedFamily = new[] { "Trebuchet MS", "Arial", "Calibri", "Liberation Sans", "DejaVu Sans" }
            .FirstOrDefault(candidate => PdfCore.PdfEmbeddedFontFamily.TryFromSystem(candidate, out _));
        if (installedFamily == null) return;

        string html = "<style>body{margin:0;font-family:'Missing Document Font','" + installedFamily + "',sans-serif}"
            + "ul{display:flex;flex-wrap:wrap;width:760px;margin:0;padding:0;list-style:none}"
            + "li{display:inline-block;margin-left:11px;padding-right:16px}"
            + "a{display:block;font-size:15px;line-height:1.5}"
            + "@media print{a::after{content:' (' attr(href) ')'}}"
            + "</style><ul><li><a href='https://www.w3.org/WAI/'>Home</a></li>"
            + "<li><a href='https://www.w3.org/WAI/design-develop/'>Design &amp; Develop</a></li></ul>";
        var options = new HtmlPdfExportOptions {
            PageSize = new OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Inches(816D / HtmlRenderOptions.CssPixelsPerInch), global::OfficeIMO.OfficeLength.Inches(900D / HtmlRenderOptions.CssPixelsPerInch)),
            Margins = HtmlRenderMargins.All(0D),
            HonorCssPageRules = false
        };
        options.ResourcePolicy.AllowDocumentFontEmbedding = true;

        byte[] pdf = (HtmlConversionDocument.Parse(html).ToPdf(options)).ToBytes();
        string extracted = PdfCore.PdfReadDocument.Open(pdf).ExtractText();

        Assert.Contains("Home (https://www.w3.org/WAI/)", extracted, StringComparison.Ordinal);
        Assert.Contains("Design & Develop (https://www.w3.org/WAI/design-develop/)", extracted, StringComparison.Ordinal);
        Assert.True(PdfCore.PdfDiagnostics.Analyze(pdf).EmbeddedFontCount > 0);
    }

    [Fact]
    public void HtmlPdf_InstalledBoldFaceUsesItsFontProgramForCoveredText() {
        string? installedFamily = new[] { "Trebuchet MS", "Arial", "Calibri", "Liberation Sans", "DejaVu Sans" }
            .FirstOrDefault(candidate => PdfCore.PdfEmbeddedFontFamily.TryFromSystem(candidate, out PdfCore.PdfEmbeddedFontFamily? family)
                && family?.Bold is byte[] bold
                && !bold.SequenceEqual(family.Regular));
        if (installedFamily == null) return;
        Assert.True(PdfCore.PdfEmbeddedFontFamily.TryFromSystem(installedFamily, out PdfCore.PdfEmbeddedFontFamily? expected));

        var options = new HtmlPdfExportOptions();
        options.ResourcePolicy.AllowDocumentFontEmbedding = true;
        HtmlPdfRenderResult result = HtmlPdfRenderedConverter.Convert(
            HtmlConversionDocument.Parse("<p style=\"font-family:'" + installedFamily + "'\"><strong>Bold heading</strong> Normal body</p>"),
            options);

        PdfCore.PdfEmbeddedFontFamily embedded = result.Document.Options.NamedFontFamilies[installedFamily];
        Assert.Equal(expected!.Bold, embedded.Bold);
        Assert.Contains("Bold heading", PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.Document.ToBytes())).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlPdf_TrueTypeCollectionKeepsCoveredBoldFaceWhenRegularHasBroaderCoverage() {
        if (!PdfCore.PdfEmbeddedFontFamily.TryFromSystem("Helvetica Neue", out PdfCore.PdfEmbeddedFontFamily? expected)
            || expected?.Bold == null
            || expected.Bold.SequenceEqual(expected.Regular)) return;

        var options = new HtmlPdfExportOptions();
        options.ResourcePolicy.AllowDocumentFontEmbedding = true;
        HtmlPdfRenderResult result = HtmlPdfRenderedConverter.Convert(
            HtmlConversionDocument.Parse("<p style=\"font-family:'Helvetica Neue'\"><strong>Exploring Planet Uranus Resource Page</strong></p>"),
            options);

        PdfCore.PdfEmbeddedFontFamily embedded = result.Document.Options.NamedFontFamilies["Helvetica Neue"];
        Assert.Equal(expected.Bold, embedded.Bold);
        Assert.NotEqual(embedded.Regular, embedded.Bold);
        HtmlRenderText title = Assert.Single(result.RenderResult!.Document.Pages[0].Visuals
            .OfType<HtmlRenderText>(), text => text.Text.Contains("Exploring Planet Uranus", StringComparison.Ordinal));
        double paintedWidth = Assert.IsType<double>(PdfCore.PdfWriter.MeasurePositionedText(
            new PdfCore.PdfTextRun(title.Text, bold: true, fontSize: global::OfficeIMO.OfficeLength.Points(title.Font.Size),
                fontFamily: "Helvetica Neue"), result.Document.Options));
        Assert.Equal(paintedWidth, Assert.IsType<double>(title.TextAdvanceWidth), 3);
        Assert.Contains("Exploring Planet Uranus Resource Page",
            PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.Document.ToBytes())).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlPdf_TrueTypeCollectionRetainsRegularOnlyGlyphInBoldRun() {
        if (!PdfCore.PdfEmbeddedFontFamily.TryFromSystem("Helvetica Neue", out PdfCore.PdfEmbeddedFontFamily? family)
            || family?.Bold == null) return;
        const string privateUseGlyph = "\uF6C0";
        var regular = PdfCore.PdfFontProgramCache.GetTrueType(family.Regular, null);
        var bold = PdfCore.PdfFontProgramCache.GetTrueType(family.Bold, null);
        if (!regular.TryGetGlyphId(privateUseGlyph[0], out _) || bold.TryGetGlyphId(privateUseGlyph[0], out _)) return;

        var options = new HtmlPdfExportOptions();
        options.ResourcePolicy.AllowDocumentFontEmbedding = true;
        HtmlPdfRenderResult result = HtmlPdfRenderedConverter.Convert(
            HtmlConversionDocument.Parse("<div style=\"font-family:'Helvetica Neue'\"><strong>Before "
                + privateUseGlyph + " after</strong><strong> Fallback 中</strong></div>"),
            options);

        Assert.Equal(family.Bold, result.Document.Options.NamedFontFamilies["Helvetica Neue"].Bold);
        HtmlRenderText mixed = Assert.Single(result.RenderResult!.Document.Pages[0].Visuals
            .OfType<HtmlRenderText>(), text => text.Text.Contains(privateUseGlyph, StringComparison.Ordinal));
        double measuredWidth = 0D;
        foreach ((string part, bool isBold) in new[] {
                     ("Before ", true), (privateUseGlyph, false), (" after", true)
                 }) {
            measuredWidth += Assert.IsType<double>(PdfCore.PdfWriter.MeasurePositionedText(
                new PdfCore.PdfTextRun(part, bold: isBold, fontSize: global::OfficeIMO.OfficeLength.Points(mixed.Font.Size),
                    fontFamily: "Helvetica Neue"), result.Document.Options));
        }
        Assert.Equal(measuredWidth, Assert.IsType<double>(mixed.TextAdvanceWidth), 3);
        string extracted = PdfCore.PdfReadDocument.Open(result.Document.ToBytes()).ExtractText();
        Assert.True(extracted.Contains(privateUseGlyph, StringComparison.Ordinal),
            string.Join("; ", result.ConversionReport.Warnings.Select(warning => warning.Code + ": " + warning.Message)));
    }

    [Fact]
    public void HtmlPdf_InstalledRegularOnlyGlyphSurvivesWebFontFirstCssList() {
        if (!PdfCore.PdfEmbeddedFontFamily.TryFromSystem("Helvetica Neue", out PdfCore.PdfEmbeddedFontFamily? family)
            || family?.Bold == null) return;
        const string privateUseGlyph = "\uF6C0";
        var regular = PdfCore.PdfFontProgramCache.GetTrueType(family.Regular, null);
        var bold = PdfCore.PdfFontProgramCache.GetTrueType(family.Bold, null);
        if (!regular.TryGetGlyphId(privateUseGlyph[0], out _) || bold.TryGetGlyphId(privateUseGlyph[0], out _)) return;

        string html = "<style>" + CreatePortableEmbeddedFontFaceCss("Scoped Web")
            + "strong{font-family:'Scoped Web','Helvetica Neue';font-size:24px}</style>"
            + "<strong>Alpha " + privateUseGlyph + " omega</strong>";
        var options = new HtmlPdfExportOptions();
        options.ResourcePolicy.AllowDocumentFontEmbedding = true;

        HtmlPdfRenderResult result = HtmlPdfRenderedConverter.Convert(HtmlConversionDocument.Parse(html), options);
        Assert.Contains(privateUseGlyph, string.Concat(result.RenderResult!.Document.Pages
            .SelectMany(page => page.Visuals).OfType<HtmlRenderText>().Select(run => run.Text)), StringComparison.Ordinal);
        string extracted = PdfCore.PdfReadDocument.Open(result.Document.ToBytes()).ExtractText();
        Assert.True(extracted.Contains(privateUseGlyph, StringComparison.Ordinal),
            string.Join("; ", result.ConversionReport.Warnings.Select(warning => warning.Code + ": " + warning.Message)));
    }

    [Fact]
    public void HtmlPdf_MixedInstalledFaceKeepsTightLineVerticalMetrics() {
        if (!PdfCore.PdfEmbeddedFontFamily.TryFromSystem("Helvetica Neue", out PdfCore.PdfEmbeddedFontFamily? family)
            || family?.Bold == null) return;
        const string privateUseGlyph = "\uF6C0";
        var regular = PdfCore.PdfFontProgramCache.GetTrueType(family.Regular, null);
        var bold = PdfCore.PdfFontProgramCache.GetTrueType(family.Bold, null);
        if (!regular.TryGetGlyphId(privateUseGlyph[0], out _) || bold.TryGetGlyphId(privateUseGlyph[0], out _)) return;

        var options = new HtmlPdfExportOptions();
        options.ResourcePolicy.AllowDocumentFontEmbedding = true;
        HtmlPdfRenderResult result = HtmlPdfRenderedConverter.Convert(
            HtmlConversionDocument.Parse("<div style=\"font-family:'Helvetica Neue';font-size:50px;line-height:10px\"><strong>A"
                + privateUseGlyph + "A</strong></div>"), options);
        HtmlRenderText text = Assert.Single(result.RenderResult!.Document.Pages[0].Visuals
            .OfType<HtmlRenderText>(), run => run.Text.Contains(privateUseGlyph, StringComparison.Ordinal));
        double ascent = Math.Max(regular.GetAscender(text.Font.Size), bold.GetAscender(text.Font.Size));
        double descent = Math.Max(regular.GetDescender(text.Font.Size), bold.GetDescender(text.Font.Size));
        double expectedY = text.LayoutY + (10D - ascent - descent) / 2D + ascent - text.Font.Size;

        Assert.Equal(expectedY, text.Y, 3);
        Assert.Equal(Math.Max(0D, ascent - text.Font.Size), text.PaintTopOverflow, 3);
        Assert.Contains(privateUseGlyph,
            PdfCore.PdfReadDocument.Open(result.Document.ToBytes()).ExtractText(), StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlPdf_InstalledFontMeasurementUsesNextCssFamilyForMissingWebGlyph() {
        string? installedFamily = new[] { "Trebuchet MS", "Arial", "Calibri", "Liberation Sans", "DejaVu Sans" }
            .FirstOrDefault(candidate => PdfCore.PdfEmbeddedFontFamily.TryFromSystem(candidate, out _));
        if (installedFamily == null) return;

        string html = "<style>" + CreatePortableEmbeddedFontFaceCss("Scoped Web")
            + "p{font-family:'Scoped Web','" + installedFamily + "';font-size:20px}</style>"
            + "<p>AΩ</p>";
        var options = new HtmlPdfExportOptions {
            PdfOptions = { TextFallbacks = PdfCore.PdfTextFallbackFeatures.None }
        };
        options.ResourcePolicy.AllowDocumentFontEmbedding = true;

        byte[] pdf = (HtmlConversionDocument.Parse(html).ToPdf(options)).ToBytes();
        string rawPdf = PdfSyntaxText.Read(pdf);

        Assert.Matches(@"/BaseFont /(?:[A-Z]{6}\+)?" + System.Text.RegularExpressions.Regex.Escape("ScopedWeb-Regular"), rawPdf);
        Assert.Contains("AΩ", PdfCore.PdfReadDocument.Open(pdf).ExtractText(), StringComparison.Ordinal);
        Assert.True(PdfCore.PdfDiagnostics.Analyze(pdf).EmbeddedFontCount >= 2);
    }

    [Fact]
    public void HtmlPdf_FontMeasurementUsesTheSameCoveringNamedFallbackAsPdfOutput() {
        byte[] latin = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('A');
        byte[] greek = ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs('Ω');
        var options = new HtmlPdfExportOptions {
            Margins = HtmlRenderMargins.All(0D),
            PdfOptions = { TextFallbacks = PdfCore.PdfTextFallbackFeatures.None }
        };
        options.ResourcePolicy.AllowDocumentFontEmbedding = true;
        options.PdfOptions.RegisterNamedFontFamily(new PdfCore.PdfEmbeddedFontFamily("LatinOnly", latin));
        options.PdfOptions.RegisterNamedFontFamily(new PdfCore.PdfEmbeddedFontFamily("GreekFallback", greek));

        HtmlPdfRenderResult result = HtmlPdfRenderedConverter.Convert(
            HtmlConversionDocument.Parse("<p style='margin:0;font:40px LatinOnly,GreekFallback'>ΩΩ</p>"), options);
        HtmlRenderText text = Assert.Single(result.RenderResult!.Document.Pages[0].Visuals.OfType<HtmlRenderText>());
        double expected = Assert.IsType<double>(PdfCore.PdfWriter.MeasurePositionedText(
            new PdfCore.PdfTextRun("ΩΩ", fontSize: global::OfficeIMO.OfficeLength.Points(40D), fontFamily: "GreekFallback"),
            result.Document.Options));

        Assert.Equal(expected, Assert.IsType<double>(text.TextAdvanceWidth), 3);
        Assert.Contains("ΩΩ", PdfCore.PdfDocument.Load(new System.IO.MemoryStream(result.Document.ToBytes())).ExtractText(), StringComparison.Ordinal);
    }
}
