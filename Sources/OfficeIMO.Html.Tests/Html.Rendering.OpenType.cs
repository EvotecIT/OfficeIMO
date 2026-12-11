using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.TestAssets;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    [Fact]
    public void HtmlRendering_OpenTypeCssFlowsThroughLayoutSceneAndSvg() {
        const string text = "OfficeIMO 0123";
        const string html = "<p style=\"margin:0;font-family:'OfficeIMO Shaping Test';"
            + "font-kerning:none;font-variant-ligatures:no-common-ligatures discretionary-ligatures;"
            + "font-variant-numeric:oldstyle-nums tabular-nums slashed-zero;"
            + "font-variant-east-asian:jis04 proportional-width ruby;"
            + "font-feature-settings:'ss01' 2,'dlig' off;font-palette:dark\">" + text + "</p>";
        var provider = new ManagedTextShapingTestAssets.RecordingProvider();
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 260D,
            ViewportHeight = 80D,
            Margins = HtmlRenderMargins.All(0D),
            TextShapingProvider = provider
        };
        options.Fonts.Add(
            ManagedTextShapingTestAssets.FamilyName,
            ManagedTextShapingTestAssets.CreateFont(text.Distinct().Select(character => (int)character).ToArray()));

        HtmlConversionDocument document = HtmlConversionDocument.Parse(html);
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(document, options);
        HtmlRenderText visual = Assert.Single(
            EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>(),
            item => item.Text.Contains("OfficeIMO", StringComparison.Ordinal));
        OfficeTextShapingRequest[] layoutRequests = provider.Requests
            .Where(item => item.Text.Contains("OfficeIMO", StringComparison.Ordinal)).ToArray();
        Assert.NotEmpty(layoutRequests);
        int layoutRequestCount = provider.Requests.Count;
        string svg = Encoding.UTF8.GetString(document.ToImage(options.WithFormat(OfficeImageExportFormat.Svg)).Bytes);

        Assert.Equal("dark", visual.FontPalette);
        Assert.Equal(0, visual.FeatureSettings.Features["kern"]);
        Assert.Equal(0, visual.FeatureSettings.Features["liga"]);
        Assert.Equal(0, visual.FeatureSettings.Features["clig"]);
        Assert.Equal(0, visual.FeatureSettings.Features["dlig"]);
        Assert.Equal(1, visual.FeatureSettings.Features["onum"]);
        Assert.Equal(1, visual.FeatureSettings.Features["tnum"]);
        Assert.Equal(1, visual.FeatureSettings.Features["zero"]);
        Assert.Equal(1, visual.FeatureSettings.Features["jp04"]);
        Assert.Equal(1, visual.FeatureSettings.Features["pwid"]);
        Assert.Equal(1, visual.FeatureSettings.Features["ruby"]);
        Assert.Equal(2, visual.FeatureSettings.Features["ss01"]);
        Assert.All(layoutRequests, request => Assert.True(request.FeatureSettings.Equals(visual.FeatureSettings)));
        Assert.Contains(provider.Requests.Skip(layoutRequestCount), exported =>
            exported.Text.Contains("OfficeIMO", StringComparison.Ordinal)
            && exported.FeatureSettings.Equals(visual.FeatureSettings));
        OfficeRasterImage svgRaster = RasterizeHtmlImageSvg(svg);
        Assert.True(ContainsColor(svgRaster, pixel => pixel.A > 0 && pixel.R < 40 && pixel.G < 40 && pixel.B < 40));
        Assert.True(HtmlComputedStyleEngine.IsApplicableSupports("(font-feature-settings:'liga' 1)"));
        Assert.True(HtmlComputedStyleEngine.IsApplicableSupports("(font-variant-numeric:tabular-nums)"));
        Assert.True(HtmlComputedStyleEngine.IsApplicableSupports("(font-palette:dark)"));
    }

    [Fact]
    public void HtmlRendering_OpenTypeFeaturesAreInheritedAndCanBeOverridden() {
        const string html = "<div style=\"font-kerning:none;font-feature-settings:'liga' 1\">"
            + "<span id='inherited'>fi</span><span id='overridden' style=\"font-kerning:normal;font-feature-settings:'liga' 0\">fi</span></div>";
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render(html, new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 180D,
            ViewportHeight = 80D,
            Margins = HtmlRenderMargins.All(0D)
        });
        HtmlRenderText[] visuals = EnumerateRenderVisuals(rendered.Pages[0].Scene)
            .OfType<HtmlRenderText>()
            .Where(item => item.Text == "fi")
            .ToArray();

        Assert.Equal(2, visuals.Length);
        Assert.Contains(visuals, item => item.FeatureSettings.Features["kern"] == 0 && item.FeatureSettings.Features["liga"] == 1);
        Assert.Contains(visuals, item => item.FeatureSettings.Features["kern"] == 1 && item.FeatureSettings.Features["liga"] == 0);
    }

    [Fact]
    public void HtmlRendering_OpenTypeLigaturesReachRasterAndSearchablePdfOutput() {
        byte[] font = ManagedTextShapingTestAssets.CreateFontWithLigature('f', 'i');
        string fontSource = "@font-face{font-family:'OfficeIMO Shaping Test';src:url('data:font/ttf;base64,"
            + Convert.ToBase64String(font) + "')}";
        string enabledHtml = "<style>" + fontSource
            + "p{margin:0;font:32px 'OfficeIMO Shaping Test';font-feature-settings:'liga' 1}</style><p>fi</p>";
        string disabledHtml = "<style>" + fontSource
            + "p{margin:0;font:32px 'OfficeIMO Shaping Test';font-feature-settings:'liga' 0}</style><p>fi</p>";
        var renderOptions = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 100D,
            ViewportHeight = 60D,
            Margins = HtmlRenderMargins.All(0D)
        };

        byte[] enabledPng = HtmlConversionDocument.Parse(enabledHtml)
            .ToImage(renderOptions.WithFormat(OfficeImageExportFormat.Png)).Bytes;
        byte[] disabledPng = HtmlConversionDocument.Parse(disabledHtml)
            .ToImage(renderOptions.WithFormat(OfficeImageExportFormat.Png)).Bytes;
        OfficeRasterImage enabledSvg = RasterizeHtmlImageSvg(HtmlConversionDocument.Parse(enabledHtml).ToSvg(renderOptions));
        OfficeRasterImage disabledSvg = RasterizeHtmlImageSvg(HtmlConversionDocument.Parse(disabledHtml).ToSvg(renderOptions));
        var pdfOptions = new HtmlPdfExportOptions(renderOptions) {
            PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false }
        };
        byte[] enabledPdf = (HtmlConversionDocument.Parse(enabledHtml).ToPdf(pdfOptions)).ToBytes();
        byte[] disabledPdf = (HtmlConversionDocument.Parse(disabledHtml).ToPdf(pdfOptions)).ToBytes();
        PdfCore.PdfReadDocument enabledRead = PdfCore.PdfReadDocument.Open(enabledPdf);
        PdfCore.PdfReadDocument disabledRead = PdfCore.PdfReadDocument.Open(disabledPdf);

        Assert.NotEqual(enabledPng, disabledPng);
        Assert.NotEqual(enabledSvg.GetPixels(), disabledSvg.GetPixels());
        HtmlRenderDocument enabledScene = HtmlRenderTestDriver.Render(enabledHtml, renderOptions);
        HtmlRenderDocument disabledScene = HtmlRenderTestDriver.Render(disabledHtml, renderOptions);
        HtmlRenderText[] enabledText = enabledScene.Pages.SelectMany(page => EnumerateRenderVisuals(page.Scene))
            .OfType<HtmlRenderText>().ToArray();
        HtmlRenderText[] disabledText = disabledScene.Pages.SelectMany(page => EnumerateRenderVisuals(page.Scene))
            .OfType<HtmlRenderText>().ToArray();
        // This fixture maps f/i to glyphs 1/2 and their authored liga to glyph 3.
        // Retained outlines and embedded text operators must paint the same glyphs.
        Assert.Equal(new[] { 3 }, ObservePaintedTrueTypeGlyphs(enabledScene, enabledText).Select(glyph => glyph.GlyphId));
        Assert.Equal(new[] { 1, 2 }, ObservePaintedTrueTypeGlyphs(disabledScene, disabledText).Select(glyph => glyph.GlyphId));
        enabledScene.ThrowIfLoss();
        disabledScene.ThrowIfLoss();
        OfficeImageExportResult enabledSavedImage = Assert.Single(PdfCore.PdfImageExportExtensions.ToImages(
            enabledRead, new PdfCore.PdfImageExportOptions { Format = OfficeImageExportFormat.Png }));
        OfficeImageExportResult disabledSavedImage = Assert.Single(PdfCore.PdfImageExportExtensions.ToImages(
            disabledRead, new PdfCore.PdfImageExportOptions { Format = OfficeImageExportFormat.Png }));
        Assert.NotEqual(enabledSavedImage.Bytes, disabledSavedImage.Bytes);
        Assert.Equal("fi", enabledRead.ExtractText().Trim());
        Assert.Equal("fi", disabledRead.ExtractText().Trim());
    }

    [Fact]
    public void HtmlRendering_FontPaletteSelectsManagedColorGlyphPalette() {
        byte[] font = ManagedTextShapingTestAssets.CreateColorFont('A');
        var options = new HtmlRenderOptions {
            Mode = HtmlRenderMode.Continuous,
            ViewportWidth = 90D,
            ViewportHeight = 60D,
            Margins = HtmlRenderMargins.All(0D)
        };
        options.Fonts.Add("Color Test", font);
        const string shared = "margin:0;font-family:'Color Test';font-size:40px;line-height:48px;color:black;font-palette:";
        HtmlConversionDocument light = HtmlConversionDocument.Parse("<p style=\"" + shared + "light\">A</p>");
        HtmlConversionDocument dark = HtmlConversionDocument.Parse("<p style=\"" + shared + "dark\">A</p>");
        HtmlRenderDocument lightRendered = HtmlRenderTestDriver.Render(light, options);
        HtmlRenderText lightVisual = Assert.Single(EnumerateRenderVisuals(lightRendered.Pages[0].Scene).OfType<HtmlRenderText>());
        OfficeDrawingText lightDrawingText = Assert.Single(DrawingTestTraversal.Elements(lightRendered.Pages[0].CreateDrawing()).OfType<OfficeDrawingText>());

        Assert.Equal("light", lightVisual.FontPalette);
        Assert.Equal("light", lightDrawingText.FontPalette);
        Assert.True(OfficePngReader.TryDecode(light.ToImage(options.WithFormat(OfficeImageExportFormat.Png)).Bytes, out OfficeRasterImage? lightImage));
        Assert.True(OfficePngReader.TryDecode(dark.ToImage(options.WithFormat(OfficeImageExportFormat.Png)).Bytes, out OfficeRasterImage? darkImage));
        string darkSvg = Encoding.UTF8.GetString(dark.ToImage(options.WithFormat(OfficeImageExportFormat.Svg)).Bytes);
        byte[] darkPdf = (dark.ToPdf(new HtmlPdfExportOptions(options))).ToBytes();
        OfficeColor[] pdfPaints = DrawingTestTraversal.Elements(PdfCore.PdfDocument.Load(new System.IO.MemoryStream(darkPdf)).Render.Drawing(1))
            .OfType<OfficeDrawingShape>()
            .Select(shape => shape.Shape.FillColor ?? OfficeColor.Transparent)
            .ToArray();

        Assert.NotNull(lightImage);
        Assert.NotNull(darkImage);
        Assert.True(ContainsColor(lightImage!, pixel => pixel.R > 220 && pixel.G < 40 && pixel.B < 40), DescribeColors(lightImage!));
        Assert.True(ContainsColor(lightImage!, pixel => pixel.B > 220 && pixel.R < 40 && pixel.G < 40));
        Assert.True(ContainsColor(darkImage!, pixel => pixel.R > 220 && pixel.G > 220 && pixel.B < 40));
        Assert.True(ContainsColor(darkImage!, pixel => pixel.G > 90 && pixel.R < 40 && pixel.B < 40));
        OfficeRasterImage darkSvgImage = RasterizeHtmlImageSvg(darkSvg);
        Assert.True(ContainsColor(darkSvgImage, pixel => pixel.R > 220 && pixel.G > 220 && pixel.B < 40));
        Assert.True(ContainsColor(darkSvgImage, pixel => pixel.G > 90 && pixel.R < 40 && pixel.B < 40));
        Assert.Contains(OfficeColor.Yellow, pdfPaints);
        Assert.Contains(OfficeColor.FromRgb(0, 128, 0), pdfPaints);
        Assert.Equal("A", PdfCore.PdfReadDocument.Open(darkPdf).ExtractText().Trim());
    }

    private static bool ContainsColor(OfficeRasterImage image, Func<OfficeColor, bool> predicate) {
        for (int y = 0; y < image.Height; y++) {
            for (int x = 0; x < image.Width; x++) {
                if (predicate(image.GetPixel(x, y))) return true;
            }
        }
        return false;
    }

    private static string DescribeColors(OfficeRasterImage image) {
        var counts = new Dictionary<OfficeColor, int>();
        for (int y = 0; y < image.Height; y++) {
            for (int x = 0; x < image.Width; x++) {
                OfficeColor color = image.GetPixel(x, y);
                counts[color] = counts.TryGetValue(color, out int count) ? count + 1 : 1;
            }
        }
        return string.Join(", ", counts.OrderByDescending(pair => pair.Value).Take(12).Select(pair => pair.Key + "=" + pair.Value));
    }
}
